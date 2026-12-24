#!/usr/bin/env python3
"""Differential compatibility comparator for Visual Blood VBA probe records.

Validates schema-1 observation/prediction JSON records against candidate output
(either raw `case_id|VarType|value` rows or a schema-1 candidate JSON record),
enforcing exact profile and canonical source SHA-256 verification.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path
from typing import Any

SCHEMA_VERSION = 1

VARTYPE_NAMES: dict[int, str] = {
    0: "Empty",
    1: "Null",
    2: "Integer",
    3: "Long",
    4: "Single",
    5: "Double",
    6: "Currency",
    7: "Date",
    8: "String",
    9: "Object",
    10: "Error",
    11: "Boolean",
    12: "Variant",
    13: "DataObject",
    14: "Decimal",
    17: "Byte",
    20: "LongLong",
}

QUIRK_NOTES: dict[str, str] = {
    "uninitialized": "Uninitialized Variant starts Empty",
    "null_add": "Null propagates through addition",
    "true_as_integer": "Boolean True coerces to -1",
    "round_2_5": "Banker's rounding: CInt(2.5) = 2",
    "round_3_5": "Banker's rounding: CInt(3.5) = 4",
    "concat": "Ampersand concatenates as String",
    "lower_bound": "Explicit negative LBound preserved",
    "upper_bound": "Array UBound is inclusive",
    "byref": "Direct argument mutates caller ByRef",
    "parenthesized": "Extra parens pass temporary copy",
    "integer_product_error": "Integer * Integer overflows (Error 6)",
    "long_product": "Widened operand avoids overflow",
}

OBSERVATION_REFERENCE_REQUIRED = ("host_product", "process_arch", "locale")
# VBA names its engine in one field and VBScript in the other.
OBSERVATION_ENGINE_FIELDS = ("vba_engine_version", "script_engine_version")
OBSERVATION_SOURCE_REQUIRED = ("canonical_sha256",)
OBSERVATION_CAPTURE_REQUIRED = ("method", "captured_at_utc", "reviewed_origin")
COMMON_REQUIRED = ("schema", "kind", "case", "profile", "outcome", "result")


def _is_int(value: Any) -> bool:
    return isinstance(value, int) and not isinstance(value, bool)


def _is_nonempty_str(value: Any) -> bool:
    return isinstance(value, str) and value.strip() != ""


def canonical_sha256_bytes(data: bytes) -> str:
    """Compute SHA-256 over LF-normalized canonical bytes (matching Git storage)."""
    normalized = data.replace(b"\r\n", b"\n").replace(b"\r", b"\n")
    return hashlib.sha256(normalized).hexdigest()


def canonical_sha256_file(path: Path) -> str:
    return canonical_sha256_bytes(path.read_bytes())


def format_vartype(tag: str | int | None) -> str:
    if tag is None:
        return "—"
    try:
        num = int(tag)
    except (TypeError, ValueError):
        return str(tag)
    name = VARTYPE_NAMES.get(num)
    return f"{num} ({name})" if name else str(num)


def validate_reference_record(record: Any) -> list[str]:
    """Validate a schema-1 observation or prediction JSON record."""
    errors: list[str] = []
    if not isinstance(record, dict):
        return ["Reference record must be a JSON object."]

    schema = record.get("schema")
    if not _is_int(schema) or schema != SCHEMA_VERSION:
        errors.append(f"Unsupported or missing schema version: {schema!r} (expected {SCHEMA_VERSION}).")
        return errors

    for key in COMMON_REQUIRED:
        if key not in record or record[key] is None:
            errors.append(f"Missing required field: '{key}'.")

    kind = record.get("kind")
    if kind not in ("observation", "prediction"):
        errors.append(f"Invalid 'kind': {kind!r} (expected 'observation' or 'prediction').")

    for str_key in ("case", "profile", "outcome"):
        if str_key in record and not _is_nonempty_str(record[str_key]):
            errors.append(f"Field '{str_key}' must be a non-empty string.")

    result = record.get("result")
    if not isinstance(result, dict):
        errors.append("Field 'result' must be a JSON object.")
    elif "rows" not in result and "value" not in result:
        errors.append("Field 'result' must contain 'rows' or 'value'.")

    if kind == "observation":
        source = record.get("source")
        if not isinstance(source, dict):
            errors.append("Observation missing required 'source' object.")
        else:
            for key in OBSERVATION_SOURCE_REQUIRED:
                if not _is_nonempty_str(source.get(key)):
                    errors.append(f"Observation missing required field: 'source.{key}'.")

        reference = record.get("reference")
        if not isinstance(reference, dict):
            errors.append("Observation missing required 'reference' object.")
        else:
            for key in OBSERVATION_REFERENCE_REQUIRED:
                if not _is_nonempty_str(reference.get(key)):
                    errors.append(f"Observation missing required field: 'reference.{key}'.")
            if not any(_is_nonempty_str(reference.get(key)) for key in OBSERVATION_ENGINE_FIELDS):
                errors.append("Observation missing required field: 'reference.vba_engine_version' (or 'script_engine_version').")

        capture = record.get("capture")
        if not isinstance(capture, dict):
            errors.append("Observation missing required 'capture' object.")
        else:
            for key in OBSERVATION_CAPTURE_REQUIRED:
                val = capture.get(key)
                if val is None or (isinstance(val, str) and val.strip() == "") or (isinstance(val, list) and len(val) == 0):
                    errors.append(f"Observation missing required field: 'capture.{key}'.")
            has_runner = _is_nonempty_str(capture.get("runner_blob_sha1")) or _is_nonempty_str(capture.get("runner_revision"))
            if not has_runner:
                errors.append("Observation missing required field: 'capture.runner_blob_sha1' (or 'runner_revision').")
            has_repeat = (
                _is_nonempty_str(capture.get("repeat_id"))
                or (isinstance(capture.get("repeat_ids"), list) and len(capture["repeat_ids"]) > 0)
            )
            if not has_repeat:
                errors.append("Observation missing required field: 'capture.repeat_ids' (or 'repeat_id').")

    return errors


def _parse_single_row(raw: str, index: int) -> tuple[dict[str, str] | None, str | None, str | None]:
    """Parse one `case_id|VarType|value` row.

    Returns (parsed_row, error_kind, error_message).
    """
    if not isinstance(raw, str):
        return None, "invalid_row", f"Row {index + 1} is not a string: {raw!r}."
    if raw == "":
        return None, "truncated_row", f"Row {index + 1} is empty."

    parts = raw.split("|", 2)
    if len(parts) < 3:
        return None, "truncated_row", f"Row {index + 1} is truncated (expected 'case_id|VarType|value'): {raw!r}."

    case_id, vartype_str, value = parts
    if case_id == "":
        return None, "invalid_row", f"Row {index + 1} has empty case_id: {raw!r}."
    if not vartype_str.isdigit():
        return None, "invalid_row", f"Row {index + 1} has non-numeric VarType {vartype_str!r}: {raw!r}."

    return {
        "case_id": case_id,
        "vartype": vartype_str,
        "value": value,
        "raw": raw,
    }, None, None


def parse_probe_rows(rows: list[str] | str) -> tuple[list[dict[str, str]], list[dict[str, Any]]]:
    """Parse raw text or a list of row strings into structured probe rows and errors."""
    if isinstance(rows, str):
        lines = rows.splitlines()
        if lines and lines[-1] == "":
            lines = lines[:-1]
    else:
        lines = list(rows)

    parsed: list[dict[str, str]] = []
    errors: list[dict[str, Any]] = []
    seen: dict[str, int] = {}

    for idx, line in enumerate(lines):
        item, err_kind, err_msg = _parse_single_row(line, idx)
        if err_kind is not None or item is None:
            errors.append({"kind": err_kind, "index": idx, "message": err_msg, "raw": line})
            continue
        cid = item["case_id"]
        if cid in seen:
            errors.append({
                "kind": "duplicate_row",
                "index": idx,
                "case_id": cid,
                "first_index": seen[cid],
                "message": f"Duplicate case_id '{cid}' at row {idx + 1} (first seen at row {seen[cid] + 1}).",
                "raw": line,
            })
            continue
        seen[cid] = idx
        parsed.append(item)

    return parsed, errors


def _make_base_report(
    *,
    reference: dict[str, Any] | None = None,
    candidate_profile: str | None = None,
) -> dict[str, Any]:
    ref = reference if isinstance(reference, dict) else {}
    return {
        "schema": SCHEMA_VERSION,
        "status": "invalid_record",
        "match": False,
        "case": ref.get("case"),
        "profile": ref.get("profile"),
        "candidate_profile": candidate_profile,
        "reference_kind": ref.get("kind"),
        "reference_build": ref.get("reference") if isinstance(ref.get("reference"), dict) else None,
        "source_digest": None,
        "outcome": None,
        "counts": {
            "reference_rows": 0,
            "candidate_rows": 0,
            "matched": 0,
            "mismatched": 0,
            "missing": 0,
            "extra": 0,
        },
        "first_diff_index": None,
        "diffs": [],
        "errors": [],
        "rows": [],
    }


def parse_candidate_input(
    raw_text: str,
    candidate_format: str = "auto",
) -> tuple[dict[str, Any] | None, list[str] | None, list[str]]:
    """Parse candidate input as either a schema-1 JSON object or raw probe rows.

    Returns (candidate_json_or_none, raw_rows_or_none, errors).
    """
    stripped = raw_text.lstrip("\ufeff").strip()
    is_json = (candidate_format == "json") or (candidate_format == "auto" and stripped.startswith("{"))
    if is_json:
        try:
            obj = json.loads(raw_text.lstrip("\ufeff"))
        except json.JSONDecodeError as exc:
            return None, None, [f"Invalid candidate JSON: {exc}"]
        if not isinstance(obj, dict):
            return None, None, ["Candidate JSON must be an object."]
        if "schema" in obj and (not _is_int(obj["schema"]) or obj["schema"] != SCHEMA_VERSION):
            return None, None, [f"Unsupported candidate schema version: {obj.get('schema')!r} (expected {SCHEMA_VERSION})."]
        result = obj.get("result")
        if not isinstance(result, dict) or ("rows" not in result and "value" not in result):
            return None, None, ["Candidate JSON missing 'result' with 'rows' or 'value'."]
        return obj, None, []

    lines = raw_text.lstrip("\ufeff").splitlines()
    if lines and lines[-1] == "":
        lines = lines[:-1]
    return None, lines, []


def _compare_single_value_results(
    report: dict[str, Any],
    ref_result: dict[str, Any],
    cand_result: dict[str, Any],
) -> dict[str, Any]:
    ref_type = str(ref_result.get("type", ""))
    cand_type = str(cand_result.get("type", ""))
    ref_val = str(ref_result.get("value", ""))
    cand_val = str(cand_result.get("value", ""))
    case_id = str(report.get("case") or "result")

    report["counts"]["reference_rows"] = 1
    report["counts"]["candidate_rows"] = 1

    type_ok = ref_type == cand_type
    val_ok = ref_val == cand_val
    matched = type_ok and val_ok

    if matched:
        report["counts"]["matched"] = 1
        report["status"] = "matched"
        report["match"] = True
        diff_kind = "match"
    else:
        report["counts"]["mismatched"] = 1
        report["first_diff_index"] = 0
        report["status"] = "mismatched"
        diff_kind = "vartype_mismatch" if not type_ok else "value_mismatch"
        report["diffs"].append({
            "index": 0,
            "row_number": 1,
            "kind": diff_kind,
            "case_id": case_id,
            "expected": {"type": ref_type, "value": ref_val},
            "actual": {"type": cand_type, "value": cand_val},
        })

    report["rows"].append({
        "index": 0,
        "case_id": case_id,
        "expected_vartype": ref_type,
        "actual_vartype": cand_type,
        "expected_value": ref_val,
        "actual_value": cand_val,
        "status": diff_kind,
    })
    return report


def compare_records(
    reference: Any,
    *,
    candidate_json: dict[str, Any] | None = None,
    candidate_rows: list[str] | str | None = None,
    source_path: Path | None = None,
    expected_profile: str | None = None,
) -> dict[str, Any]:
    """Compare a schema-1 observation/prediction record against candidate output."""
    cand_profile = None
    if isinstance(candidate_json, dict) and isinstance(candidate_json.get("profile"), str):
        cand_profile = candidate_json["profile"]
    elif expected_profile is not None:
        cand_profile = expected_profile

    report = _make_base_report(
        reference=reference if isinstance(reference, dict) else None,
        candidate_profile=cand_profile,
    )

    val_errors = validate_reference_record(reference)
    if val_errors:
        report["status"] = "invalid_record"
        report["errors"].extend(val_errors)
        return report

    assert isinstance(reference, dict)
    ref_profile = reference["profile"]

    # Profile verification.
    if expected_profile is not None and expected_profile != ref_profile:
        report["status"] = "profile_mismatch"
        report["errors"].append(
            f"Profile mismatch: reference profile is '{ref_profile}', requested profile is '{expected_profile}'."
        )
        return report

    if isinstance(candidate_json, dict) and "profile" in candidate_json:
        if candidate_json["profile"] != ref_profile:
            report["status"] = "profile_mismatch"
            report["errors"].append(
                f"Profile mismatch: reference profile is '{ref_profile}', candidate profile is '{candidate_json['profile']}'."
            )
            return report

    # Source canonical SHA-256 verification.
    ref_source = reference.get("source") if isinstance(reference.get("source"), dict) else None
    ref_sha = ref_source.get("canonical_sha256") if ref_source else None
    cand_source = candidate_json.get("source") if isinstance(candidate_json, dict) and isinstance(candidate_json.get("source"), dict) else None
    cand_sha = cand_source.get("canonical_sha256") if cand_source else None

    if source_path is not None:
        if not source_path.is_file():
            report["status"] = "stale_input"
            report["errors"].append(f"Source file not found: '{source_path}'.")
            return report
        actual_sha = canonical_sha256_file(source_path)
        if _is_nonempty_str(ref_sha):
            ref_sha_norm = ref_sha.strip().lower()
            cand_sha_norm = cand_sha.strip().lower() if _is_nonempty_str(cand_sha) else None
            digest_ok = (actual_sha == ref_sha_norm) and (cand_sha_norm is None or cand_sha_norm == actual_sha)
            report["source_digest"] = {
                "path": str(source_path),
                "expected": ref_sha_norm,
                "actual": actual_sha,
                "candidate": cand_sha_norm,
                "matched": digest_ok,
            }
            if not digest_ok:
                report["status"] = "stale_input"
                if actual_sha != ref_sha_norm:
                    report["errors"].append(
                        f"Stale input: reference canonical_sha256 ({ref_sha_norm}) != live source ({actual_sha})."
                    )
                if cand_sha_norm is not None and cand_sha_norm != actual_sha:
                    report["errors"].append(
                        f"Stale input: candidate canonical_sha256 ({cand_sha_norm}) != live source ({actual_sha})."
                    )
                return report
        elif reference["kind"] == "observation":
            report["status"] = "stale_input"
            report["errors"].append("Observation missing 'source.canonical_sha256'.")
            return report
        else:
            report["source_digest"] = {
                "path": str(source_path),
                "expected": None,
                "actual": actual_sha,
                "candidate": cand_sha.strip().lower() if _is_nonempty_str(cand_sha) else None,
                "matched": True,
                "note": "Prediction record has no source.canonical_sha256; live digest recorded only.",
            }
    elif _is_nonempty_str(ref_sha):
        ref_sha_norm = ref_sha.strip().lower()
        cand_sha_norm = cand_sha.strip().lower() if _is_nonempty_str(cand_sha) else None
        if cand_sha_norm is not None and cand_sha_norm != ref_sha_norm:
            report["source_digest"] = {
                "expected": ref_sha_norm,
                "actual": None,
                "candidate": cand_sha_norm,
                "matched": False,
            }
            report["status"] = "stale_input"
            report["errors"].append(
                f"Stale input: candidate canonical_sha256 ({cand_sha_norm}) != reference ({ref_sha_norm})."
            )
            return report
        report["source_digest"] = {
            "expected": ref_sha_norm,
            "actual": None,
            "candidate": cand_sha_norm,
            "matched": None,
            "note": "No --source file provided; digest not checked against live source.",
        }

    # Outcome comparison when candidate is JSON with an explicit outcome.
    ref_outcome = reference["outcome"]
    cand_outcome = candidate_json.get("outcome") if isinstance(candidate_json, dict) else None
    if cand_outcome is not None:
        outcome_ok = cand_outcome == ref_outcome
        report["outcome"] = {
            "expected": ref_outcome,
            "actual": cand_outcome,
            "matched": outcome_ok,
        }
        if not outcome_ok:
            report["status"] = "mismatched"
            report["first_diff_index"] = 0
            report["errors"].append(
                f"Outcome mismatch: expected '{ref_outcome}', got '{cand_outcome}'."
            )
            report["diffs"].append({
                "index": 0,
                "row_number": 1,
                "kind": "outcome_mismatch",
                "expected": ref_outcome,
                "actual": cand_outcome,
            })
            return report
    else:
        report["outcome"] = {"expected": ref_outcome, "actual": None, "matched": None}

    # Extract reference result.
    ref_result = reference["result"]
    if "rows" not in ref_result:
        if isinstance(candidate_json, dict) and "value" in candidate_json.get("result", {}):
            return _compare_single_value_results(report, ref_result, candidate_json["result"])
        report["status"] = "invalid_record"
        report["errors"].append("Reference record uses single-value 'result.value'; candidate must provide JSON 'result.value'.")
        return report

    raw_ref_rows = ref_result["rows"]
    if not isinstance(raw_ref_rows, list):
        report["status"] = "invalid_record"
        report["errors"].append("Reference 'result.rows' must be a list.")
        return report

    if isinstance(candidate_json, dict):
        cand_result = candidate_json["result"]
        if "rows" not in cand_result or not isinstance(cand_result["rows"], list):
            report["status"] = "invalid_record"
            report["errors"].append("Candidate JSON 'result.rows' must be a list.")
            return report
        raw_cand_rows: list[str] | str = cand_result["rows"]
    elif candidate_rows is not None:
        raw_cand_rows = candidate_rows
    else:
        report["status"] = "invalid_record"
        report["errors"].append("No candidate input provided.")
        return report

    parsed_ref, ref_parse_errors = parse_probe_rows(raw_ref_rows)
    parsed_cand, cand_parse_errors = parse_probe_rows(raw_cand_rows)

    report["counts"]["reference_rows"] = len(parsed_ref)
    report["counts"]["candidate_rows"] = len(parsed_cand)

    structural_errors = [
        {"side": "reference", **err} for err in ref_parse_errors
    ] + [
        {"side": "candidate", **err} for err in cand_parse_errors
    ]
    if structural_errors:
        report["errors"].extend(err["message"] for err in structural_errors)
        kinds = {err["kind"] for err in structural_errors}
        if "duplicate_row" in kinds:
            report["status"] = "duplicate_row"
        elif "truncated_row" in kinds:
            report["status"] = "truncated_row"
        else:
            report["status"] = "invalid_row"
        report["diffs"].extend(structural_errors)
        report["first_diff_index"] = min(err["index"] for err in structural_errors)
        return report

    # Row-by-row comparison preserving row order.
    max_len = max(len(parsed_ref), len(parsed_cand))
    matched_count = 0
    mismatched_count = 0
    missing_count = 0
    extra_count = 0

    for i in range(max_len):
        ref_row = parsed_ref[i] if i < len(parsed_ref) else None
        cand_row = parsed_cand[i] if i < len(parsed_cand) else None

        if ref_row is not None and cand_row is None:
            missing_count += 1
            if report["first_diff_index"] is None:
                report["first_diff_index"] = i
            report["diffs"].append({
                "index": i,
                "row_number": i + 1,
                "kind": "missing_row",
                "case_id": ref_row["case_id"],
                "expected": ref_row["raw"],
                "actual": None,
            })
            report["rows"].append({
                "index": i,
                "case_id": ref_row["case_id"],
                "expected_vartype": ref_row["vartype"],
                "actual_vartype": None,
                "expected_value": ref_row["value"],
                "actual_value": None,
                "status": "missing_row",
            })
        elif ref_row is None and cand_row is not None:
            extra_count += 1
            if report["first_diff_index"] is None:
                report["first_diff_index"] = i
            report["diffs"].append({
                "index": i,
                "row_number": i + 1,
                "kind": "extra_row",
                "case_id": cand_row["case_id"],
                "expected": None,
                "actual": cand_row["raw"],
            })
            report["rows"].append({
                "index": i,
                "case_id": cand_row["case_id"],
                "expected_vartype": None,
                "actual_vartype": cand_row["vartype"],
                "expected_value": None,
                "actual_value": cand_row["value"],
                "status": "extra_row",
            })
        else:
            assert ref_row is not None and cand_row is not None
            cid_ok = ref_row["case_id"] == cand_row["case_id"]
            vt_ok = ref_row["vartype"] == cand_row["vartype"]
            val_ok = ref_row["value"] == cand_row["value"]
            if cid_ok and vt_ok and val_ok:
                matched_count += 1
                row_status = "match"
            else:
                mismatched_count += 1
                if report["first_diff_index"] is None:
                    report["first_diff_index"] = i
                if not cid_ok:
                    row_status = "order_mismatch"
                elif not vt_ok and not val_ok:
                    row_status = "vartype_and_value_mismatch"
                elif not vt_ok:
                    row_status = "vartype_mismatch"
                else:
                    row_status = "value_mismatch"
                report["diffs"].append({
                    "index": i,
                    "row_number": i + 1,
                    "kind": row_status,
                    "case_id": ref_row["case_id"],
                    "candidate_case_id": cand_row["case_id"],
                    "expected": ref_row["raw"],
                    "actual": cand_row["raw"],
                    "expected_vartype": ref_row["vartype"],
                    "actual_vartype": cand_row["vartype"],
                    "expected_value": ref_row["value"],
                    "actual_value": cand_row["value"],
                })
            report["rows"].append({
                "index": i,
                "case_id": ref_row["case_id"],
                "candidate_case_id": cand_row["case_id"],
                "expected_vartype": ref_row["vartype"],
                "actual_vartype": cand_row["vartype"],
                "expected_value": ref_row["value"],
                "actual_value": cand_row["value"],
                "status": row_status,
            })

    report["counts"] = {
        "reference_rows": len(parsed_ref),
        "candidate_rows": len(parsed_cand),
        "matched": matched_count,
        "mismatched": mismatched_count,
        "missing": missing_count,
        "extra": extra_count,
    }

    if missing_count > 0 and mismatched_count == 0 and extra_count == 0:
        report["status"] = "truncated_row"
        report["match"] = False
    elif mismatched_count == 0 and missing_count == 0 and extra_count == 0:
        report["status"] = "matched"
        report["match"] = True
    else:
        report["status"] = "mismatched"
        report["match"] = False

    return report


def render_scorecard(report: dict[str, Any]) -> str:
    """Render a deadpan Markdown parity scorecard table."""
    lines: list[str] = [
        "# Visual Blood vs Microsoft Reference — VBA Quirks Parity Scorecard",
        "",
    ]

    status = report.get("status", "unknown")
    counts = report.get("counts", {})
    ref_total = counts.get("reference_rows", 0)
    matched = counts.get("matched", 0)
    profile = report.get("profile") or "unknown"
    case_name = report.get("case") or "unknown"
    ref_kind = report.get("reference_kind") or "unknown"

    lines.append(f"- **Case:** `{case_name}`")
    lines.append(f"- **Profile:** `{profile}` (reference kind: `{ref_kind}`)")

    ref_build = report.get("reference_build")
    if isinstance(ref_build, dict):
        host = ref_build.get("host_product", "unknown")
        office_ver = ref_build.get("office_file_version") or ref_build.get("excel_version") or "unknown"
        vbe = ref_build.get("vba_engine_version", "unknown")
        arch = ref_build.get("process_arch", "unknown")
        lines.append(f"- **Reference build:** {host} {office_ver} ({arch}), VBE `{vbe}`")

    digest = report.get("source_digest")
    if isinstance(digest, dict) and digest.get("expected"):
        short_exp = digest["expected"][:12]
        if digest.get("matched") is True:
            lines.append(f"- **Source SHA-256:** `{short_exp}` (verified)")
        elif digest.get("matched") is False:
            short_act = (digest.get("actual") or "missing")[:12]
            lines.append(f"- **Source SHA-256:** `{short_exp}` != `{short_act}` (**STALE INPUT**)")
        else:
            lines.append(f"- **Source SHA-256:** `{short_exp}` (unchecked)")

    verdict_label = {
        "matched": "PASS — 100% Faithfully Cursed",
        "mismatched": "FAIL — Parity Divergence Detected",
        "truncated_row": "FAIL — Truncated Output",
        "duplicate_row": "FAIL — Duplicate Probe ID",
        "stale_input": "FAIL — Stale Source Digest",
        "profile_mismatch": "FAIL — Profile Mismatch",
        "invalid_record": "FAIL — Invalid Reference Record",
        "invalid_row": "FAIL — Malformed Probe Row",
    }.get(status, f"FAIL — {status}")

    lines.append(f"- **Status:** `{status}` — **{verdict_label}**")
    if ref_total > 0:
        lines.append(f"- **Score:** **{matched}/{ref_total}** rows matched")

    errors = report.get("errors") or []
    if errors:
        lines.append("")
        lines.append("## Errors")
        lines.append("")
        for err in errors:
            lines.append(f"- {err}")

    rows = report.get("rows") or []
    if rows:
        lines.append("")
        lines.append("| # | Case ID | VarType (Ref -> Cand) | Value (Ref -> Cand) | Quirk | Verdict |")
        lines.append("|---:|---|---|---|---|---|")
        for row in rows:
            idx = row["index"] + 1
            cid = row["case_id"]
            cand_cid = row.get("candidate_case_id")
            case_col = f"`{cid}`" if not cand_cid or cand_cid == cid else f"`{cid}` -> `{cand_cid}`"
            exp_vt = format_vartype(row.get("expected_vartype"))
            act_vt = format_vartype(row.get("actual_vartype"))
            vt_col = exp_vt if exp_vt == act_vt else f"{exp_vt} -> {act_vt}"
            exp_val = "—" if row.get("expected_value") is None else f"`{row['expected_value']}`"
            act_val = "—" if row.get("actual_value") is None else f"`{row['actual_value']}`"
            val_col = exp_val if exp_val == act_val else f"{exp_val} -> {act_val}"
            quirk = QUIRK_NOTES.get(cid, "—")
            rstatus = row.get("status", "unknown")
            vcol = "MATCH" if rstatus == "match" else f"DIFF ({rstatus})"
            lines.append(f"| {idx} | {case_col} | {vt_col} | {val_col} | {quirk} | {vcol} |")

    if report.get("first_diff_index") is not None and rows:
        lines.append("")
        lines.append(f"First differing index: `{report['first_diff_index']}` (row {report['first_diff_index'] + 1}).")

    lines.append("")
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Compare a schema-1 VBA probe observation/prediction JSON against candidate output."
    )
    parser.add_argument("--reference", required=True, type=Path, help="Schema-1 observation or prediction JSON file.")
    parser.add_argument("--candidate", required=True, type=Path, help="Candidate output file (raw rows or schema-1 JSON).")
    parser.add_argument("--source", type=Path, default=None, help="Live .bas source file for canonical SHA-256 check.")
    parser.add_argument("--profile", default=None, help="Expected profile identifier to enforce.")
    parser.add_argument(
        "--candidate-format",
        choices=("auto", "raw", "json"),
        default="auto",
        help="How to parse the candidate file (default: auto).",
    )
    parser.add_argument(
        "--format",
        choices=("json", "scorecard"),
        default="json",
        help="Output format (default: json).",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        ref_raw = args.reference.read_text(encoding="utf-8-sig")
        reference = json.loads(ref_raw)
    except (OSError, json.JSONDecodeError) as exc:
        report = _make_base_report()
        report["errors"].append(f"Failed to read reference JSON: {exc}")
        output = json.dumps(report, indent=2) if args.format == "json" else render_scorecard(report)
        print(output)
        return 1

    try:
        cand_raw = args.candidate.read_text(encoding="utf-8-sig")
    except OSError as exc:
        report = _make_base_report(reference=reference if isinstance(reference, dict) else None)
        report["errors"].append(f"Failed to read candidate file: {exc}")
        output = json.dumps(report, indent=2) if args.format == "json" else render_scorecard(report)
        print(output)
        return 1

    cand_json, cand_rows, cand_errors = parse_candidate_input(cand_raw, candidate_format=args.candidate_format)
    if cand_errors:
        report = _make_base_report(reference=reference if isinstance(reference, dict) else None)
        report["status"] = "invalid_record"
        report["errors"].extend(cand_errors)
        output = json.dumps(report, indent=2) if args.format == "json" else render_scorecard(report)
        print(output)
        return 1

    report = compare_records(
        reference,
        candidate_json=cand_json,
        candidate_rows=cand_rows,
        source_path=args.source,
        expected_profile=args.profile,
    )

    if args.format == "json":
        print(json.dumps(report, indent=2))
    else:
        print(render_scorecard(report), end="")

    return 0 if report["status"] == "matched" else 1


if __name__ == "__main__":
    raise SystemExit(main())
