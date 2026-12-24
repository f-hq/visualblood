"""The VBScript part of the conformance corpus: discovery, digest and output form.

Each case under `tests/conformance/vbscript/` is one script. What it prints is its
result. `capture_vbscript.sh` records that from `cscript.exe`, and `run_conformance.py`
compares it with Visual Blood.
"""

from __future__ import annotations

from dataclasses import dataclass
import hashlib
import json
from pathlib import Path
import sys
import tomllib

DIFF_DIR = Path(__file__).resolve().parent
if str(DIFF_DIR) not in sys.path:
    sys.path.insert(0, str(DIFF_DIR))

import compare  # noqa: E402

FOLDER = "vbscript"
REQUIRED_KEYS = {"id", "script", "profiles", "stage", "capabilities", "instruction_limit"}


@dataclass(frozen=True)
class ScriptCase:
    case_id: str
    path: Path
    instruction_limit: int
    prediction: list[str]


def output_lines(data: bytes) -> list[str]:
    """Lines of an output. CRLF and LF end a line alike, and the last one must be ended."""
    text = data.decode("utf-8").replace("\r\n", "\n")
    if "\r" in text:
        raise ValueError("output holds a bare carriage return")
    if text and not text.endswith("\n"):
        raise ValueError("output does not end with a line break")
    return text.split("\n")[:-1]


def discover(corpus: Path) -> list[ScriptCase]:
    """Read and check every script case, ordered by id."""
    cases = []
    for manifest_path in sorted((corpus / FOLDER).glob("*/manifest.toml")):
        folder = manifest_path.parent
        manifest = tomllib.loads(manifest_path.read_text(encoding="utf-8"))
        if set(manifest) != REQUIRED_KEYS:
            raise ValueError(f"{manifest_path}: expected exactly the keys {sorted(REQUIRED_KEYS)}")
        if manifest["id"] != f"{FOLDER}.{folder.name}":
            raise ValueError(f"{manifest_path}: id {manifest['id']!r} does not match its folder")
        script = folder / manifest["script"]
        if script.parent != folder or script.suffix != ".vbs" or not script.is_file():
            raise ValueError(f"{manifest_path}: 'script' must name a .vbs file next to the manifest")
        if not script.read_bytes().isascii():
            raise ValueError(f"{script}: cscript.exe reads other characters by the machine's code page")
        limit = manifest["instruction_limit"]
        if not isinstance(limit, int) or isinstance(limit, bool) or limit <= 0:
            raise ValueError(f"{manifest_path}: 'instruction_limit' must be a positive number")
        prediction = json.loads((folder / "prediction.json").read_text(encoding="utf-8"))
        problems = compare.validate_reference_record(prediction)
        if problems or prediction["kind"] != "prediction" or prediction["case"] != manifest["id"]:
            raise ValueError(f"{folder}: bad prediction.json: {'; '.join(problems) or 'wrong kind or case'}")
        cases.append(ScriptCase(manifest["id"], script, limit, prediction["output"]))
    if not cases:
        raise ValueError(f"{corpus / FOLDER}: no script cases")
    return cases


def digest(corpus: Path) -> str:
    """Digest of every manifest and script."""
    total = hashlib.sha256()
    for path in sorted((corpus / FOLDER).rglob("*")):
        if path.is_file() and (path.name == "manifest.toml" or path.suffix == ".vbs"):
            rel = path.relative_to(corpus).as_posix()
            total.update(f"{rel}\0{compare.canonical_sha256_file(path)}\n".encode("utf-8"))
    return total.hexdigest()


def observed_outputs(record: dict) -> dict[str, list[str]]:
    """Case id to output lines of an observation."""
    outputs = {}
    for row in record["result"]["rows"]:
        if set(row) != {"case", "output"} or row["case"] in outputs:
            raise ValueError("observation has a bad or duplicate row")
        outputs[row["case"]] = row["output"]
    return outputs
