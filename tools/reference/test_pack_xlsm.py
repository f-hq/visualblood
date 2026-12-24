#!/usr/bin/env python3
"""Unit tests for tools/reference/pack_xlsm.py."""

from __future__ import annotations

from pathlib import Path
import random
import struct
import sys
import tempfile
import unittest
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parent))

import pack_xlsm as px


def _parse_cfb_v3(data: bytes) -> dict[str, bytes | dict]:
    """Minimal CFB v3 reader to validate layout, chains, mini-stream, and RB-tree."""
    assert data[:8] == px.CFB_SIGNATURE
    (
        minor,
        major,
        byte_order,
        sector_shift,
        mini_shift,
        _res,
        num_dir_sects,
        num_fat_sects,
        first_dir_sect,
        _tx_sig,
        mini_cutoff,
        first_minifat_sect,
        num_minifat_sects,
        first_difat_sect,
        num_difat_sects,
    ) = struct.unpack_from("<HHHHH6sIIIIIIIII", data, 24)
    assert major == 3
    assert byte_order == 0xFFFE
    assert sector_shift == 9
    assert mini_shift == 6
    assert num_dir_sects == 0
    assert mini_cutoff == 4096
    assert first_difat_sect == px.ENDOFCHAIN
    assert num_difat_sects == 0
    assert len(data) % 512 == 0

    difat = list(struct.unpack_from("<109I", data, 76))
    fat_sectors = difat[:num_fat_sects]
    assert len(fat_sectors) == num_fat_sects

    def read_sector(sid: int) -> bytes:
        off = 512 + sid * 512
        assert 512 <= off < len(data)
        return data[off : off + 512]

    fat: list[int] = []
    for fsid in fat_sectors:
        fat.extend(struct.unpack("<128I", read_sector(fsid)))

    def read_chain(start: int, table: list[int], chunk_reader) -> bytes:
        out = bytearray()
        seen: set[int] = set()
        cur = start
        while cur != px.ENDOFCHAIN:
            assert cur not in seen, f"Cycle in sector chain at {cur}"
            seen.add(cur)
            out.extend(chunk_reader(cur))
            cur = table[cur]
        return bytes(out)

    dir_raw = read_chain(first_dir_sect, fat, read_sector)
    entries = []
    for off in range(0, len(dir_raw), 128):
        name_raw, name_len, obj_type, color, left, right, child, _clsid, _state, _ct, _mt, start, size = (
            struct.unpack_from("<64sHBBIII16sIQQIQ", dir_raw, off)
        )
        name = name_raw[: max(0, name_len - 2)].decode("utf-16le") if name_len >= 2 else ""
        entries.append((name, obj_type, color, left, right, child, start, size))

    assert entries[0][0] == "Root Entry"
    assert entries[0][1] == px.OBJ_ROOT
    assert entries[0][2] == px.COLOR_BLACK

    mini_stream = b""
    minifat: list[int] = []
    if entries[0][7] > 0:
        mini_stream = read_chain(entries[0][6], fat, read_sector)[: entries[0][7]]
        assert num_minifat_sects > 0
        minifat_raw = read_chain(first_minifat_sect, fat, read_sector)
        minifat = list(struct.unpack(f"<{len(minifat_raw) // 4}I", minifat_raw))

    def read_mini_sector(msid: int) -> bytes:
        off = msid * 64
        assert off + 64 <= len(mini_stream)
        return mini_stream[off : off + 64]

    def check_rbtree(root_id: int) -> list[int]:
        if root_id == px.NOSTREAM:
            return []
        assert entries[root_id][2] == px.COLOR_BLACK
        visited: list[int] = []

        def dfs(nid: int, parent_color: int) -> int:
            if nid == px.NOSTREAM:
                return 1
            color = entries[nid][2]
            if parent_color == px.COLOR_RED:
                assert color == px.COLOR_BLACK, "Red node has red child"
            left_bh = dfs(entries[nid][3], color)
            visited.append(nid)
            right_bh = dfs(entries[nid][4], color)
            assert left_bh == right_bh, "Black-height mismatch"
            return left_bh + (1 if color == px.COLOR_BLACK else 0)

        dfs(root_id, px.COLOR_BLACK)
        keys = [px._cfb_name_key(entries[i][0]) for i in visited]
        assert keys == sorted(keys), f"RB-tree out of MS-CFB order: {keys}"
        return visited

    def extract_dir(entry_idx: int) -> dict[str, bytes | dict]:
        child_ids = check_rbtree(entries[entry_idx][5])
        node: dict[str, bytes | dict] = {}
        for cid in child_ids:
            name, obj_type, _color, _l, _r, _ch, start, size = entries[cid]
            if obj_type == px.OBJ_STORAGE:
                node[name] = extract_dir(cid)
            elif obj_type == px.OBJ_STREAM:
                if size == 0:
                    node[name] = b""
                elif size < 4096:
                    node[name] = read_chain(start, minifat, read_mini_sector)[:size]
                else:
                    node[name] = read_chain(start, fat, read_sector)[:size]
        return node

    return extract_dir(0)


class OvbaCompressionTests(unittest.TestCase):
    def test_roundtrip_edge_cases(self) -> None:
        rng = random.Random(42)
        cases = [
            b"",
            b"A",
            b"AB",
            b"ABC",
            b"AAAAAAAAAAAAAAAAAAAA",
            b"abcdefghijklmnopqrstuvwxyz",
            b"0123456789abcdef" * 300,  # > 4096 bytes, repetitive
            bytes(range(256)) * 16,  # exact 4096 bytes
            bytes(range(256)) * 16 + b"tail",  # 4100 bytes
            b"X" * 4095,
            b"X" * 4096,
            b"X" * 4097,
            b"Z" * 8192 + b"end",
            bytes(rng.getrandbits(8) for _ in range(100)),
        ]
        for payload in cases:
            with self.subTest(length=len(payload)):
                compressed = px.compress_ovba(payload)
                self.assertEqual(compressed[0], 0x01)
                self.assertEqual(px.decompress_ovba(compressed), payload)

    def test_incompressible_chunk_uses_raw_flag(self) -> None:
        rng = random.Random(12345)
        payload = bytes(rng.getrandbits(8) for _ in range(4096))
        compressed = px.compress_ovba(payload)
        (header,) = struct.unpack_from("<H", compressed, 1)
        self.assertEqual(header, 0x3FFF)
        self.assertEqual(len(compressed), 1 + 2 + 4096)
        self.assertEqual(px.decompress_ovba(compressed), payload)

    def test_roundtrip_real_vba_probes(self) -> None:
        probes_path = Path(__file__).resolve().parents[2] / "tests" / "probes" / "VbaProbes.bas"
        raw = probes_path.read_bytes()
        compressed = px.compress_ovba(raw)
        self.assertLess(len(compressed), len(raw))
        self.assertEqual(px.decompress_ovba(compressed), raw)


class CfbLayoutTests(unittest.TestCase):
    def test_mixed_mini_and_regular_streams(self) -> None:
        large_blob = bytes((i * 37) & 0xFF for i in range(9000))
        tree = {
            "PROJECT": b"hello",
            "EMPTY": b"",
            "SMALL": b"A" * 4095,
            "EXACT4K": b"B" * 4096,
            "LARGE": large_blob,
            "Sub": {
                "One": b"1" * 64,
                "Two": b"2" * 65,
                "Alpha": b"alpha",
                "beta": b"beta",
            },
        }
        cfb = px.build_cfb_v3(tree)
        parsed = _parse_cfb_v3(cfb)
        self.assertEqual(parsed, tree)


class XlsmPackTests(unittest.TestCase):
    def test_pack_xlsm_structure_and_ovba_contents(self) -> None:
        probes_path = Path(__file__).resolve().parents[2] / "tests" / "probes" / "VbaProbes.bas"
        expected_src = px._normalize_crlf(probes_path.read_bytes())

        with tempfile.TemporaryDirectory() as tmp:
            out_xlsm = Path(tmp) / "VbaProbes.xlsm"
            px.pack_xlsm([probes_path], out_xlsm)

            with zipfile.ZipFile(out_xlsm, "r") as zf:
                names = set(zf.namelist())
                self.assertEqual(
                    names,
                    {
                        "[Content_Types].xml",
                        "_rels/.rels",
                        "xl/workbook.xml",
                        "xl/_rels/workbook.xml.rels",
                        "xl/worksheets/sheet1.xml",
                        "xl/styles.xml",
                        "xl/vbaProject.bin",
                    },
                )
                content_types = zf.read("[Content_Types].xml").decode("utf-8")
                self.assertIn("application/vnd.ms-excel.sheet.macroEnabled.main+xml", content_types)
                self.assertIn("application/vnd.ms-office.vbaProject", content_types)

                wb_rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
                self.assertIn("http://schemas.microsoft.com/office/2006/relationships/vbaProject", wb_rels)

                wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
                self.assertIn('codeName="ThisWorkbook"', wb_xml)

                sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
                self.assertIn('codeName="Sheet1"', sheet_xml)

                vba_bin = zf.read("xl/vbaProject.bin")

        parsed = _parse_cfb_v3(vba_bin)
        self.assertIn("PROJECT", parsed)
        self.assertIn("PROJECTwm", parsed)
        self.assertIn("VBA", parsed)

        project_text = parsed["PROJECT"].decode("cp1252")
        self.assertIn("Document=ThisWorkbook/&H00000000", project_text)
        self.assertIn("Document=Sheet1/&H00000000", project_text)
        self.assertIn("Module=VbaProbes", project_text)

        vba = parsed["VBA"]
        assert isinstance(vba, dict)
        reserved1, version, reserved2, reserved3 = struct.unpack("<HHBH", vba["_VBA_PROJECT"])
        self.assertEqual((reserved1, version, reserved2, reserved3), (0x61CC, 0xFFFF, 0x00, 0x0000))

        dir_raw = px.decompress_ovba(vba["dir"])
        self.assertIn(b"VbaProbes", dir_raw)
        self.assertIn("VbaProbes".encode("utf-16le"), dir_raw)
        self.assertEqual(px.decompress_ovba(vba["VbaProbes"]), expected_src)

    def test_class_module_loses_its_export_header(self) -> None:
        exported = (
            b"VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\n"
            b'Attribute VB_Name = "Item"\r\nAttribute VB_Exposed = False\r\nPublic N As Long\r\n'
        )
        lines = px._class_stream_source(exported).split(b"\r\n")
        self.assertEqual(lines[0], b'Attribute VB_Name = "Item"')
        self.assertTrue(lines[1].startswith(b"Attribute VB_Base = "))
        self.assertEqual(lines[2:], [b"Attribute VB_Exposed = False", b"Public N As Long", b""])
        modules = [px.VbaModule(name="Item", source_bytes=exported, is_class=True)]
        self.assertIn(b"Class=Item\r\n", px._build_project_stream(modules, "P"))
        with self.assertRaises(ValueError):
            px._class_stream_source(b"Public N As Long\r\n")

    def test_rejects_duplicate_or_reserved_names(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            mod1 = Path(tmp) / "ThisWorkbook.bas"
            mod1.write_text('Attribute VB_Name = "ThisWorkbook"\r\n', encoding="utf-8")
            with self.assertRaises(ValueError):
                px.pack_xlsm([mod1], Path(tmp) / "bad.xlsm")


if __name__ == "__main__":
    unittest.main()
