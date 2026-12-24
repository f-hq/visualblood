#!/usr/bin/env python3
"""Minimal standalone MS-OVBA / MS-CFB v3 `.xlsm` packer (stdlib Python 3 only).

Packs exported VBA modules, `.bas` for a standard module and `.cls` for a class
module, into a valid Excel macro-enabled workbook (`.xlsm`) containing
`xl/vbaProject.bin`.

Sets `VBA/_VBA_PROJECT` Version to `0xFFFF` so Excel compiles the module
sources cleanly on load without requiring precompiled p-code.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
import re
import struct
import sys
import uuid
import zipfile

# MS-CFB v3 constants
CFB_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
SECTOR_SIZE = 512
MINI_SECTOR_SIZE = 64
MINI_STREAM_CUTOFF = 4096
FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF
MAX_DIFAT_IN_HEADER = 109

# MS-CFB directory entry types and colors
OBJ_UNKNOWN = 0
OBJ_STORAGE = 1
OBJ_STREAM = 2
OBJ_ROOT = 5
COLOR_RED = 0
COLOR_BLACK = 1

# MS-OVBA constants
CODEPAGE_CP1252 = 0x04E4
LCID_EN_US = 0x00000409
SYSKIND_WIN32 = 0x00000001
SYSKIND_WIN64 = 0x00000003
VBA_PROJECT_NAMESPACE = uuid.UUID("7f3f3a70-8d1a-4c36-9f6b-1e2d3c4b5a69")
VB_NAME_RE = re.compile(rb'^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"\s*$', re.MULTILINE | re.IGNORECASE)


@dataclass(frozen=True)
class VbaModule:
    name: str
    source_bytes: bytes
    is_document: bool = False
    is_class: bool = False


def _copy_token_params(offset_in_chunk: int) -> tuple[int, int, int, int]:
    """MS-OVBA 2.4.1.3.19.1 CopyToken Help."""
    bit_count = max(4, (offset_in_chunk - 1).bit_length())
    length_mask = 0xFFFF >> bit_count
    offset_mask = (~length_mask) & 0xFFFF
    max_length = length_mask + 3
    return length_mask, offset_mask, bit_count, max_length


def compress_ovba(data: bytes) -> bytes:
    """Compress bytes using MS-OVBA 2.4.1.3 compression."""
    out = bytearray([0x01])
    if not data:
        return bytes(out)

    for chunk_start in range(0, len(data), 4096):
        raw = data[chunk_start : chunk_start + 4096]
        chunk = bytearray()
        pos = 0
        raw_len = len(raw)
        # Index 3-byte prefixes to keep worst-case searches fast on large modules.
        positions: dict[bytes, list[int]] = {}

        while pos < raw_len:
            flag_pos = len(chunk)
            chunk.append(0)
            flag_byte = 0

            for bit_idx in range(8):
                if pos >= raw_len:
                    break

                best_len = 0
                best_offset = 0
                if pos > 0 and pos + 3 <= raw_len:
                    _, _, bit_count, max_length = _copy_token_params(pos)
                    max_dist = min(pos, 1 << bit_count)
                    limit = min(max_length, raw_len - pos)
                    prefix = raw[pos : pos + 3]
                    candidates = positions.get(prefix)
                    if candidates:
                        for cand in reversed(candidates):
                            dist = pos - cand
                            if dist > max_dist:
                                break
                            # Byte-by-byte compare allows overlapping copies per MS-OVBA.
                            match_len = 3
                            while match_len < limit and raw[cand + match_len] == raw[pos + match_len]:
                                match_len += 1
                            if match_len > best_len:
                                best_len = match_len
                                best_offset = dist
                                if best_len == limit:
                                    break

                if best_len >= 3:
                    _, _, bit_count, _ = _copy_token_params(pos)
                    token = (((best_offset - 1) << (16 - bit_count)) | (best_len - 3)) & 0xFFFF
                    chunk.extend(struct.pack("<H", token))
                    flag_byte |= 1 << bit_idx
                    for k in range(best_len):
                        p = pos + k
                        if p + 3 <= raw_len:
                            positions.setdefault(raw[p : p + 3], []).append(p)
                    pos += best_len
                else:
                    chunk.append(raw[pos])
                    if pos + 3 <= raw_len:
                        positions.setdefault(raw[pos : pos + 3], []).append(pos)
                    pos += 1

            chunk[flag_pos] = flag_byte

        if len(chunk) <= 4096:
            header = ((len(chunk) - 1) & 0x0FFF) | 0xB000
            out.extend(struct.pack("<H", header))
            out.extend(chunk)
        else:
            # Incompressible chunk: store raw padded to 4096 bytes with flag=0.
            header = (4095 & 0x0FFF) | 0x3000
            out.extend(struct.pack("<H", header))
            out.extend(raw)
            if raw_len < 4096:
                out.extend(b"\x00" * (4096 - raw_len))

    return bytes(out)


def decompress_ovba(container: bytes) -> bytes:
    """Decompress bytes using MS-OVBA 2.4.1.3 decompression."""
    if not container or container[0] != 0x01:
        raise ValueError("Invalid MS-OVBA compressed container signature")

    out = bytearray()
    idx = 1
    total = len(container)

    while idx < total:
        if idx + 2 > total:
            raise ValueError("Truncated MS-OVBA chunk header")
        (header,) = struct.unpack_from("<H", container, idx)
        idx += 2

        chunk_size = (header & 0x0FFF) + 1
        chunk_sig = (header >> 12) & 0x07
        is_compressed = (header >> 15) & 0x01
        if chunk_sig != 0b011:
            raise ValueError(f"Invalid MS-OVBA chunk signature: {chunk_sig:#x}")

        chunk_end = idx + chunk_size
        if chunk_end > total:
            raise ValueError("Truncated MS-OVBA chunk payload")

        if not is_compressed:
            out.extend(container[idx:chunk_end])
            idx = chunk_end
            continue

        decompressed_chunk_start = len(out)
        while idx < chunk_end:
            flag_byte = container[idx]
            idx += 1
            for bit_idx in range(8):
                if idx >= chunk_end:
                    break
                if (flag_byte >> bit_idx) & 1:
                    if idx + 2 > chunk_end:
                        raise ValueError("Truncated MS-OVBA CopyToken")
                    (token,) = struct.unpack_from("<H", container, idx)
                    idx += 2
                    diff = len(out) - decompressed_chunk_start
                    if diff <= 0:
                        raise ValueError("CopyToken at start of chunk")
                    length_mask, offset_mask, bit_count, _ = _copy_token_params(diff)
                    length = (token & length_mask) + 3
                    offset = ((token & offset_mask) >> (16 - bit_count)) + 1
                    copy_src = len(out) - offset
                    if copy_src < decompressed_chunk_start:
                        raise ValueError("CopyToken offset points before chunk start")
                    for _ in range(length):
                        out.append(out[copy_src])
                        copy_src += 1
                else:
                    out.append(container[idx])
                    idx += 1

    return bytes(out)


def _cfb_name_key(name: str) -> tuple[int, str]:
    """MS-CFB 2.6.4 sibling sort key: length first, then uppercase code units."""
    return (len(name), name.upper())


def _dir_entry_bytes(
    name: str,
    obj_type: int,
    color: int,
    left_id: int,
    right_id: int,
    child_id: int,
    start_sector: int,
    stream_size: int,
) -> bytes:
    if obj_type == OBJ_UNKNOWN:
        name_field = b"\x00" * 64
        name_len = 0
    else:
        encoded = name.encode("utf-16le") + b"\x00\x00"
        if len(encoded) > 64:
            raise ValueError(f"CFB entry name too long: {name!r}")
        name_field = encoded.ljust(64, b"\x00")
        name_len = len(encoded)

    return struct.pack(
        "<64sHBBIII16sIQQIQ",
        name_field,
        name_len,
        obj_type,
        color,
        left_id,
        right_id,
        child_id,
        b"\x00" * 16,  # CLSID
        0,  # State bits
        0,  # Creation time
        0,  # Modified time
        start_sector,
        stream_size,
    )


def _build_rbtree(indices: list[int], names: dict[int, str], entry_meta: dict[int, list[int]]) -> int:
    """Build a balanced, valid red-black tree over sibling directory IDs.

    All internal levels are colored black and only the deepest partial level is
    colored red, which guarantees every RB-tree invariant holds.
    """
    if not indices:
        return NOSTREAM

    ordered = sorted(indices, key=lambda i: _cfb_name_key(names[i]))
    n = len(ordered)
    max_depth = n.bit_length() - 1
    is_perfect = (n & (n + 1)) == 0

    def place(lo: int, hi: int, depth: int) -> int:
        if lo > hi:
            return NOSTREAM
        mid = (lo + hi) // 2
        node = ordered[mid]
        left = place(lo, mid - 1, depth + 1)
        right = place(mid + 1, hi, depth + 1)
        color = COLOR_RED if (depth == max_depth and not is_perfect and depth > 0) else COLOR_BLACK
        entry_meta[node][0] = color
        entry_meta[node][1] = left
        entry_meta[node][2] = right
        return node

    return place(0, n - 1, 0)


def build_cfb_v3(tree: dict[str, object]) -> bytes:
    """Build an OLE Compound File Binary v3 (512-byte sectors + mini-stream).

    `tree` maps entry names to either `bytes` (stream) or nested `dict` (storage).
    """
    # Flat directory entries: index 0 is always Root Entry.
    # Each tuple: (name, obj_type, data_or_None, child_indices)
    raw_entries: list[tuple[str, int, bytes | None, list[int]]] = []
    raw_entries.append(("Root Entry", OBJ_ROOT, None, []))

    def collect(node_dict: dict[str, object], parent_idx: int) -> None:
        for name, value in node_dict.items():
            idx = len(raw_entries)
            if isinstance(value, (bytes, bytearray)):
                raw_entries.append((name, OBJ_STREAM, bytes(value), []))
            elif isinstance(value, dict):
                raw_entries.append((name, OBJ_STORAGE, None, []))
                collect(value, idx)
            else:
                raise TypeError(f"Unsupported CFB node type for {name!r}: {type(value).__name__}")
            raw_entries[parent_idx][3].append(idx)

    collect(tree, 0)

    names = {i: entry[0] for i, entry in enumerate(raw_entries)}
    # entry_meta[i] = [color, left, right, child, start_sector, size]
    entry_meta: dict[int, list[int]] = {
        i: [COLOR_BLACK, NOSTREAM, NOSTREAM, NOSTREAM, 0, 0] for i in range(len(raw_entries))
    }

    for idx, (_name, obj_type, _data, children) in enumerate(raw_entries):
        if obj_type in (OBJ_ROOT, OBJ_STORAGE) and children:
            entry_meta[idx][3] = _build_rbtree(children, names, entry_meta)

    # Sector allocator for normal 512-byte sectors.
    sectors: list[bytes] = []
    fat: list[int] = []

    def alloc_chain(blob: bytes) -> int:
        if not blob:
            return ENDOFCHAIN
        start = len(sectors)
        num_sects = (len(blob) + SECTOR_SIZE - 1) // SECTOR_SIZE
        for s in range(num_sects):
            chunk = blob[s * SECTOR_SIZE : (s + 1) * SECTOR_SIZE]
            sectors.append(chunk.ljust(SECTOR_SIZE, b"\x00"))
            fat.append(start + s + 1 if s + 1 < num_sects else ENDOFCHAIN)
        return start

    # Build mini-stream and mini-FAT for streams smaller than MINI_STREAM_CUTOFF.
    mini_stream = bytearray()
    mini_fat: list[int] = []

    for idx, (_name, obj_type, data, _children) in enumerate(raw_entries):
        if obj_type != OBJ_STREAM or data is None:
            continue
        size = len(data)
        entry_meta[idx][5] = size
        if size == 0:
            entry_meta[idx][4] = ENDOFCHAIN
        elif size < MINI_STREAM_CUTOFF:
            start_mini = len(mini_fat)
            num_mini = (size + MINI_SECTOR_SIZE - 1) // MINI_SECTOR_SIZE
            for m in range(num_mini):
                chunk = data[m * MINI_SECTOR_SIZE : (m + 1) * MINI_SECTOR_SIZE]
                mini_stream.extend(chunk.ljust(MINI_SECTOR_SIZE, b"\x00"))
                mini_fat.append(start_mini + m + 1 if m + 1 < num_mini else ENDOFCHAIN)
            entry_meta[idx][4] = start_mini
        else:
            entry_meta[idx][4] = alloc_chain(data)

    # Store mini-stream container in Root Entry.
    if mini_stream:
        entry_meta[0][4] = alloc_chain(bytes(mini_stream))
        entry_meta[0][5] = len(mini_stream)
    else:
        entry_meta[0][4] = ENDOFCHAIN
        entry_meta[0][5] = 0

    # Store mini-FAT in regular sectors.
    if mini_fat:
        minifat_bytes = bytearray()
        for val in mini_fat:
            minifat_bytes.extend(struct.pack("<I", val))
        rem = len(minifat_bytes) % SECTOR_SIZE
        if rem:
            pad_entries = (SECTOR_SIZE - rem) // 4
            minifat_bytes.extend(struct.pack("<I", FREESECT) * pad_entries)
        first_minifat_sector = alloc_chain(bytes(minifat_bytes))
        num_minifat_sectors = len(minifat_bytes) // SECTOR_SIZE
    else:
        first_minifat_sector = ENDOFCHAIN
        num_minifat_sectors = 0

    # Serialize directory entries into regular sectors.
    dir_bytes = bytearray()
    for idx, (name, obj_type, _data, _children) in enumerate(raw_entries):
        color, left, right, child, start_sect, size = entry_meta[idx]
        dir_bytes.extend(
            _dir_entry_bytes(name, obj_type, color, left, right, child, start_sect, size)
        )
    entries_per_sector = SECTOR_SIZE // 128
    pad_count = (-len(raw_entries)) % entries_per_sector
    empty_entry = _dir_entry_bytes("", OBJ_UNKNOWN, COLOR_RED, NOSTREAM, NOSTREAM, NOSTREAM, 0, 0)
    dir_bytes.extend(empty_entry * pad_count)
    first_dir_sector = alloc_chain(bytes(dir_bytes))

    # Allocate FAT sectors themselves (converges in at most 2 iterations).
    entries_per_fat = SECTOR_SIZE // 4
    num_fat_sectors = 0
    while True:
        total_sectors = len(sectors) + num_fat_sectors
        needed = (total_sectors + entries_per_fat - 1) // entries_per_fat
        if needed == num_fat_sectors:
            break
        num_fat_sectors = needed

    if num_fat_sectors > MAX_DIFAT_IN_HEADER:
        raise ValueError(f"CFB too large for header-only DIFAT: {num_fat_sectors} FAT sectors")

    fat_sector_ids: list[int] = []
    for _ in range(num_fat_sectors):
        sid = len(sectors)
        fat_sector_ids.append(sid)
        fat.append(FATSECT)
        sectors.append(b"")  # placeholder

    fat_padded = fat + [FREESECT] * (num_fat_sectors * entries_per_fat - len(fat))
    for i, sid in enumerate(fat_sector_ids):
        chunk = fat_padded[i * entries_per_fat : (i + 1) * entries_per_fat]
        sectors[sid] = struct.pack(f"<{entries_per_fat}I", *chunk)

    difat = fat_sector_ids + [FREESECT] * (MAX_DIFAT_IN_HEADER - len(fat_sector_ids))
    header = struct.pack(
        "<8s16sHHHHH6sIIIIIIIII",
        CFB_SIGNATURE,
        b"\x00" * 16,  # CLSID
        0x003E,  # Minor version
        0x0003,  # Major version 3
        0xFFFE,  # Little-endian byte order
        9,  # Sector shift (512 bytes)
        6,  # Mini sector shift (64 bytes)
        b"\x00" * 6,  # Reserved
        0,  # Number of directory sectors (0 for v3)
        num_fat_sectors,
        first_dir_sector,
        0,  # Transaction signature
        MINI_STREAM_CUTOFF,
        first_minifat_sector,
        num_minifat_sectors,
        ENDOFCHAIN,  # First DIFAT sector
        0,  # Number of DIFAT sectors
    ) + struct.pack(f"<{MAX_DIFAT_IN_HEADER}I", *difat)

    assert len(header) == SECTOR_SIZE
    return header + b"".join(sectors)


def _rec_bytes(rec_id: int, payload: bytes) -> bytes:
    return struct.pack("<HI", rec_id, len(payload)) + payload


def _build_dir_stream(modules: list[VbaModule], project_name: str, sys_kind: int) -> bytes:
    """Build uncompressed MS-OVBA 2.3.4.2 `dir` stream."""
    out = bytearray()
    name_mbcs = project_name.encode("cp1252")

    # PROJECTINFORMATION
    out.extend(_rec_bytes(0x0001, struct.pack("<I", sys_kind)))  # PROJECTSYSKIND
    out.extend(_rec_bytes(0x0002, struct.pack("<I", LCID_EN_US)))  # PROJECTLCID
    out.extend(_rec_bytes(0x0014, struct.pack("<I", LCID_EN_US)))  # PROJECTLCIDINVOKE
    out.extend(_rec_bytes(0x0003, struct.pack("<H", CODEPAGE_CP1252)))  # PROJECTCODEPAGE
    out.extend(_rec_bytes(0x0004, name_mbcs))  # PROJECTNAME
    out.extend(_rec_bytes(0x0005, b""))  # PROJECTDOCSTRING (MBCS)
    out.extend(_rec_bytes(0x0040, b""))  # PROJECTDOCSTRING (Unicode)
    out.extend(_rec_bytes(0x0006, b""))  # PROJECTHELPFILEPATH (1)
    out.extend(_rec_bytes(0x003D, b""))  # PROJECTHELPFILEPATH (2)
    out.extend(_rec_bytes(0x0007, struct.pack("<I", 0)))  # PROJECTHELPCONTEXT
    out.extend(_rec_bytes(0x0008, struct.pack("<I", 0)))  # PROJECTLIBFLAGS
    # PROJECTVERSION: Reserved=4 (uint32), VersionMajor (uint32), VersionMinor (uint16)
    out.extend(struct.pack("<HIIH", 0x0009, 4, 1, 0))
    out.extend(_rec_bytes(0x000C, b""))  # PROJECTCONSTANTS (MBCS)
    out.extend(_rec_bytes(0x003C, b""))  # PROJECTCONSTANTS (Unicode)

    # PROJECTMODULES
    out.extend(_rec_bytes(0x000F, struct.pack("<H", len(modules))))
    out.extend(_rec_bytes(0x0013, struct.pack("<H", 0xFFFF)))  # PROJECTCOOKIE

    for mod in modules:
        mod_mbcs = mod.name.encode("cp1252")
        mod_utf16 = mod.name.encode("utf-16le")
        out.extend(_rec_bytes(0x0019, mod_mbcs))  # MODULENAME
        out.extend(_rec_bytes(0x0047, mod_utf16))  # MODULENAMEUNICODE
        out.extend(_rec_bytes(0x001A, mod_mbcs))  # MODULESTREAMNAME (MBCS)
        out.extend(_rec_bytes(0x0032, mod_utf16))  # MODULESTREAMNAME (Unicode)
        out.extend(_rec_bytes(0x001C, b""))  # MODULEDOCSTRING (MBCS)
        out.extend(_rec_bytes(0x0048, b""))  # MODULEDOCSTRING (Unicode)
        out.extend(_rec_bytes(0x0031, struct.pack("<I", 0)))  # MODULEOFFSET = 0 (no p-code cache)
        out.extend(_rec_bytes(0x001E, struct.pack("<I", 0)))  # MODULEHELPCONTEXT
        out.extend(_rec_bytes(0x002C, struct.pack("<H", 0xFFFF)))  # MODULECOOKIE
        out.extend(struct.pack("<HI", 0x0022 if mod.is_document or mod.is_class else 0x0021, 0))  # MODULETYPE
        out.extend(struct.pack("<HI", 0x002B, 0))  # MODULETERMINATOR

    out.extend(struct.pack("<HI", 0x0010, 0))  # Dir Terminator
    return bytes(out)


def _build_project_stream(modules: list[VbaModule], project_name: str) -> bytes:
    """Build MS-OVBA 2.3.1 `PROJECT` text stream."""
    proj_id = str(uuid.uuid5(VBA_PROJECT_NAMESPACE, f"visualblood:{project_name}")).upper()
    lines = [f'ID="{{{proj_id}}}"']
    for mod in modules:
        if mod.is_document:
            lines.append(f"Document={mod.name}/&H00000000")
        elif mod.is_class:
            lines.append(f"Class={mod.name}")
        else:
            lines.append(f"Module={mod.name}")
    lines.extend(
        [
            f'Name="{project_name}"',
            'HelpContextID="0"',
            'VersionCompatible32="393222000"',
            "",
            "[Host Extender Info]",
            "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
            "",
            "[Workspace]",
        ]
    )
    for mod in modules:
        lines.append(f"{mod.name}=0, 0, 0, 0, C")
    return ("\r\n".join(lines) + "\r\n").encode("cp1252")


def _build_projectwm_stream(modules: list[VbaModule]) -> bytes:
    """Build MS-OVBA 2.3.3 `PROJECTwm` MBCS-to-Unicode module name map."""
    out = bytearray()
    for mod in modules:
        out.extend(mod.name.encode("cp1252") + b"\x00")
        out.extend(mod.name.encode("utf-16le") + b"\x00\x00")
    out.extend(b"\x00\x00")
    return bytes(out)


def _normalize_crlf(raw: bytes) -> bytes:
    return raw.replace(b"\r\n", b"\n").replace(b"\r", b"\n").replace(b"\n", b"\r\n")


def _class_stream_source(raw: bytes) -> bytes:
    """Turn an exported `.cls` file into the text that a class module stream holds.

    The export starts with a `VERSION ... END` block that the stream does not have, and it
    leaves out `VB_Base`, which names the interface that every class module gets.
    """
    lines = _normalize_crlf(raw).split(b"\r\n")
    first = next((i for i, line in enumerate(lines) if line.lower().startswith(b"attribute vb_name")), None)
    if first is None:
        raise ValueError("A class module needs an 'Attribute VB_Name' line")
    base = b'Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"'
    return b"\r\n".join([lines[first], base, *lines[first + 1 :]])


def _infer_module_name(path: Path, source_bytes: bytes) -> str:
    match = VB_NAME_RE.search(source_bytes)
    if match:
        return match.group(1).decode("cp1252")
    return path.stem


def build_vba_project_bin(
    bas_modules: list[VbaModule],
    project_name: str = "VBAProject",
    sys_kind: int = SYSKIND_WIN64,
    document_modules: list[VbaModule] | None = None,
) -> bytes:
    """Build a complete MS-OVBA `vbaProject.bin` CFB v3 binary.

    `document_modules` are the modules of the host's own objects. The default is a workbook with
    one sheet.
    """
    doc_modules = document_modules or [
        VbaModule(
            name="ThisWorkbook",
            is_document=True,
            source_bytes=(
                b'Attribute VB_Name = "ThisWorkbook"\r\n'
                b'Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"\r\n'
                b"Attribute VB_GlobalNameSpace = False\r\n"
                b"Attribute VB_Creatable = False\r\n"
                b"Attribute VB_PredeclaredId = True\r\n"
                b"Attribute VB_Exposed = True\r\n"
                b"Attribute VB_TemplateDerived = False\r\n"
                b"Attribute VB_Customizable = True\r\n"
            ),
        ),
        VbaModule(
            name="Sheet1",
            is_document=True,
            source_bytes=(
                b'Attribute VB_Name = "Sheet1"\r\n'
                b'Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"\r\n'
                b"Attribute VB_GlobalNameSpace = False\r\n"
                b"Attribute VB_Creatable = False\r\n"
                b"Attribute VB_PredeclaredId = True\r\n"
                b"Attribute VB_Exposed = True\r\n"
                b"Attribute VB_TemplateDerived = False\r\n"
                b"Attribute VB_Customizable = True\r\n"
            ),
        ),
    ]
    all_modules = doc_modules + list(bas_modules)

    # MS-OVBA 2.3.4.1 _VBA_PROJECT with Version=0xFFFF forces source recompilation.
    vba_project_stream = struct.pack("<HHBH", 0x61CC, 0xFFFF, 0x00, 0x0000)
    dir_compressed = compress_ovba(_build_dir_stream(all_modules, project_name, sys_kind))

    vba_storage: dict[str, object] = {
        "_VBA_PROJECT": vba_project_stream,
        "dir": dir_compressed,
    }
    for mod in all_modules:
        vba_storage[mod.name] = compress_ovba(_normalize_crlf(mod.source_bytes))

    cfb_tree: dict[str, object] = {
        "PROJECT": _build_project_stream(all_modules, project_name),
        "PROJECTwm": _build_projectwm_stream(all_modules),
        "VBA": vba_storage,
    }
    return build_cfb_v3(cfb_tree)


CONTENT_TYPES_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>
</Types>
"""

ROOT_RELS_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""

WORKBOOK_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr codeName="ThisWorkbook"/>
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
"""

WORKBOOK_RELS_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
</Relationships>
"""

SHEET1_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr codeName="Sheet1"/>
  <sheetData/>
</worksheet>
"""

STYLES_XML = """\
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>
"""


def read_modules(module_paths: list[Path], reserved_names: set[str]) -> list[VbaModule]:
    """Read `.bas` and `.cls` files and refuse a name that is used twice."""
    if not module_paths:
        raise ValueError("At least one module is required")

    modules: list[VbaModule] = []
    seen_names = set(reserved_names)
    for path in module_paths:
        raw = path.read_bytes()
        name = _infer_module_name(path, raw)
        if name.lower() in seen_names:
            raise ValueError(f"Duplicate or reserved module name: {name!r}")
        seen_names.add(name.lower())
        is_class = path.suffix.lower() == ".cls"
        source = _class_stream_source(raw) if is_class else raw
        modules.append(VbaModule(name=name, source_bytes=source, is_class=is_class))
    return modules


def write_package(output_path: Path, parts: list[tuple[str, bytes]]) -> None:
    """Write an Office package whose bytes depend on its parts only."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fixed_dt = (2026, 1, 1, 0, 0, 0)
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for arcname, content in parts:
            info = zipfile.ZipInfo(arcname, date_time=fixed_dt)
            info.compress_type = zipfile.ZIP_DEFLATED
            zf.writestr(info, content)


def pack_xlsm(module_paths: list[Path], output_path: Path, sys_kind: int = SYSKIND_WIN64) -> None:
    """Pack one or more `.bas` and `.cls` files into a minimal `.xlsm` workbook."""
    modules = read_modules(module_paths, {"thisworkbook", "sheet1"})
    vba_bin = build_vba_project_bin(modules, sys_kind=sys_kind)
    write_package(
        output_path,
        [
            ("[Content_Types].xml", CONTENT_TYPES_XML.encode("utf-8")),
            ("_rels/.rels", ROOT_RELS_XML.encode("utf-8")),
            ("xl/workbook.xml", WORKBOOK_XML.encode("utf-8")),
            ("xl/_rels/workbook.xml.rels", WORKBOOK_RELS_XML.encode("utf-8")),
            ("xl/worksheets/sheet1.xml", SHEET1_XML.encode("utf-8")),
            ("xl/styles.xml", STYLES_XML.encode("utf-8")),
            ("xl/vbaProject.bin", vba_bin),
        ],
    )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Pack .bas and .cls VBA modules into a minimal .xlsm workbook.")
    parser.add_argument("-o", "--output", required=True, type=Path, help="Output .xlsm path")
    parser.add_argument("--syskind", choices=("win32", "win64"), default="win64", help="PROJECTSYSKIND value")
    parser.add_argument("modules", nargs="+", type=Path, help="One or more .bas or .cls module files")
    args = parser.parse_args(argv)

    sys_kind = SYSKIND_WIN64 if args.syskind == "win64" else SYSKIND_WIN32
    pack_xlsm(args.modules, args.output, sys_kind=sys_kind)
    return 0


if __name__ == "__main__":
    sys.exit(main())
