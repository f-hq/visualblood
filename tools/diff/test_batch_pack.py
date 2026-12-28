#!/usr/bin/env python3
"""Unit tests for the conformance corpus and tools/diff/batch_pack.py."""

from __future__ import annotations

import json
from pathlib import Path
import struct
import sys
import tempfile
import unittest
import zipfile

REPO_ROOT = Path(__file__).resolve().parents[2]
DIFF_DIR = Path(__file__).resolve().parent
REF_DIR = REPO_ROOT / "tools" / "reference"
for path in (DIFF_DIR, REF_DIR):
    if str(path) not in sys.path:
        sys.path.insert(0, str(path))

import batch_pack as bp  # noqa: E402
import compare  # noqa: E402
import pack_xlsm as px  # noqa: E402
import test_pack_xlsm as tpx  # noqa: E402

CONFORMANCE_DIR = REPO_ROOT / "tests" / "conformance"
# This case shows what happens to a name that nothing declares.
WITHOUT_OPTION_EXPLICIT = {"const.library-names-declared"}

EXPECTED_CASES = {
    "values.uninitialized-empty",
    "values.empty-string-subtype",
    "values.null-add",
    "values.empty-add",
    "values.true-as-integer",
    "values.false-and-not",
    "values.round-2-5",
    "values.round-neg-2-5",
    "values.round-3-5",
    "values.round-vs-fix-int",
    "strings.concat-amp",
    "strings.concat-vs-plus",
    "strings.left-right-mid",
    "strings.instr-basic",
    "strings.trim-spaces-only",
    "strings.ucase-lcase",
    "strings.null-amp-string",
    "strings.null-amp-null",
    "arrays.negative-lbound",
    "arrays.option-base-explicit-lbound",
    "arrays.inclusive-ubound",
    "arrays.ubound-oob-error",
    "calls.byref-direct",
    "calls.byref-aliased-twice",
    "calls.parenthesized-temp",
    "calls.byval-copy",
    "arithmetic.integer-product-overflow",
    "arithmetic.integer-product-unhandled",
    "arithmetic.long-product-widened",
    "arithmetic.widen-after-product-overflow",
    "arithmetic.int-div-round-operands",
    "arithmetic.mod-negative-dividend",
    "arithmetic.unary-minus-exponent",
    "arithmetic.div-by-zero-error",
    "arithmetic.bankers-round-neg-3-5",
    "arithmetic.bankers-round-0-5",
    "arithmetic.int-vs-fix-negative",
    "arithmetic.cint-overflow-32768",
    "arithmetic.cint-min-neg-32768",
    "arithmetic.empty-in-arithmetic",
    "bitwise.bool-and-bool",
    "bitwise.bool-and-int",
    "bitwise.int-xor-int",
    "bitwise.not-zero-int",
    "bitwise.not-true-bool",
    "bitwise.null-and-false",
    "controlflow.for-positive-step",
    "controlflow.for-negative-step",
    "controlflow.for-zero-iterations",
    "controlflow.for-exit-for",
    "controlflow.debug-assert",
    "controlflow.select-case-ranges",
    "controlflow.do-while-loop",
    "controlflow.do-loop-until",
    "controlflow.single-line-if-else",
    "errors.on-error-goto-label",
    "errors.resume-next-continues",
    "errors.err-clear-resets",
    "errors.err-raise-custom",
    "errors.redim-preserve-keeps-data",
    "errors.option-base-1-default",
    "arithmetic.zero-div-zero-error",
    "arithmetic.integer-div-mod-edges",
    "arithmetic.power-edges",
    "bitwise.null-with-numbers",
    "errors.resume-next-failed-if",
    "errors.resume-next-failed-for",
    "errors.resume-next-failed-select",
    "errors.resume-next-failed-case",
    "errors.resume-next-failed-do",
    "strings.str-number-spacing",
    "strings.double-text-digits",
    "values.library-result-types",
    "values.variant-compare-types",
    "const.expressions-and-types",
    "const.local-hides-module",
    "const.library-keys-and-texts",
    "const.library-names-declared",
    "const.library-numbers",
    "strings.ucase-lcase-letters",
    "modules.variables-persist",
    "modules.names-across-modules",
    "classes.new-set-is-nothing",
    "classes.properties",
    "classes.with-blocks",
    "classes.initialize-terminate",
    "classes.terminate-order",
    "classes.failed-initialize",
    "classes.terminate-while-unwinding",
    "classes.error-91",
    "classes.error-438-and-424",
    "classes.late-binding",
    "classes.as-new",
    "classes.evaluation-order",
    "classes.fields-and-references",
    "classes.method-outlives-variable",
    "collection.add-item-remove",
    "collection.errors",
    "collection.holds-objects",
    "collection.nested-and-default",
    "defaults.members-with-arguments",
    "defaults.value-of-an-object",
    "events.lifetime-and-errors",
    "events.listeners-change-inside",
    "events.order-and-arguments",
    "foreach.arrays",
    "foreach.collection-changes",
    "foreach.custom-enumerator",
    "foreach.errors",
    "foreach.objects-and-nesting",
    "static.keeps-values",
    "static.objects-and-arrays",
    "errors.raise-keeps-details",
    "profile.conditional-compilation",
    "profile.long-long",
    "calls.optional-parameters",
    "calls.ismissing",
    "classes.optional-members",
    "arrays.multi-dimensional",
    "arrays.redim-preserve-dimensions",
    "arrays.for-each-order",
    "arrays.for-each-locks",
    "arrays.in-variants",
    "arrays.array-function-and-erase",
    "strings.chr-asc",
    "strings.split-join",
    "strings.instrrev-strreverse",
    "strings.instr-compare",
    "strings.string-repeat",
    "controlflow.iif",
    "strings.like-patterns",
    "arithmetic.math-functions",
    "arithmetic.round-function",
    "arithmetic.rnd-sequence",
    "values.single",
    "arrays.as-new-objects",
    "calls.float-evaluation-order",
    "arithmetic.rnd-in-expressions",
    "calls.byref-aliasing",
    "compare.option-compare-binary",
    "compare.option-compare-text",
    "controlflow.then-colon",
    "strings.hex-function",
    "strings.strcomp-function",
    "strings.val-function",
    "types.byte-arithmetic",
    "types.byte-arrays",
    "types.byte-basics",
    "types.currency-arithmetic",
    "types.currency-basics",
    "types.date-basics",
    "types.date-isdate-cstr",
    "types.enum-basics",
    "types.udt-basics",
    "types.udt-byref-byval",
    "values.cbyte-ccur-cdate",
    "values.isnumeric-function",
    "values.rgb-and-qbcolor",
    "calls.named-library-args",
    "calls.paramarray-basics",
    "classes.implements-interface",
    "classes.implements-two-interfaces",
    "classes.late-named-args",
    "classes.predeclared-default-instance",
    "modules.non-ascii-identifiers",
    "modules.option-private-module",
    "modules.type-suffixes-and-brackets",
    "modules.unicode-identifiers",
    "modules.unicode-identifiers-collision",
    "strings.filter-function",
    "strings.format-dates",
    "strings.format-numbers",
    "strings.mid-statement",
    "strings.oct-function",
    "strings.strconv-function",
    "types.date-add",
    "types.date-diff-and-part",
    "types.date-serial-and-parts",
    "controlflow.comment-continuation-and-elseif",
    "controlflow.gosub-return-and-doevents",
    "const.vba-qualified-and-optional-nothing",
    "errors.err-as-errobject-arg",
    "strings.fixed-length-strings",
    "strings.vba-qualified-dollar-funcs",
    "types.timevalue-datevalue",
    "types.udt-keyword-field",
    "types.vba-builtin-enums",
    "values.len-numeric-types",
    "classes.friend-and-class-enum",
    "controlflow.choose-and-switch",
    "errors.err-lastdllerror-and-call-raise",
    "strings.format-helpers",
    "strings.monthname-weekdayname",
    "types.len-udt",
    "const.typed-numeric-and-date",
    "types.udt-arrays",
    "strings.format-large-and-wide-decimals",
    "types.datediff-wide-and-overflow",
    "controlflow.then-colon-single-line",
    "math.financial-functions",
    "types.deftype-directives",
    "classes.callbyname",
    "errors.err-raise-help-fields",
    "strings.dollar-aliases-and-lenb",
    "arrays.assign-from-variant-and-split",
    "errors.err-description-fn",
    "errors.error-zero-arg-and-erl",
    "strings.byte-string-functions",
    "classes.implements-byref-and-member-erase",
    "types.lset-rset-and-weekday",
    "profile.cond-chain-and-cmp-aliases",
    "classes.variant-default-put",
    "types.redim-declared-udt-and-enum",
    "errors.line-number-and-named-label",
    "types.bracketed-hidden-enum-const",
    "arrays.for-each-array-element",
    "arrays.redim-udt-array-field",
    "const.interleaved-const-enum",
    "strings.lset-rset-mid-eval-once",
    "types.cdec-boundaries",
    "errors.cverr-values",
    "strings.byte-array-string-roundtrip",
    "errors.err-property-assign",
    "strings.vba-submodule-qualifiers",
    "arrays.func-return-array-byref",
    "strings.replace-edge-cases",
    "controlflow.for-bounds-eval-once",
    "types.udt-with-block",
    "strings.format-literals-and-tokens",
    "collection.unicode-and-numeric-keys",
    "arrays.erase-fixed-and-dynamic",
    "strings.format-string-patterns",
    "types.date-part-add-diff-weeks",
    "strings.val-and-instrrev-edges",
    "strings.format-helpers-rounding",
    "math.mirr-partition-cvdate",
    "strings.instr-empty-and-like-edges",
    "errors.resume-and-goto-neg1",
    "types.decimal-arithmetic-and-compare",
    "classes.property-returning-array",
    "strings.option-compare-text-funcs",
    "types.decimal-mixed-and-scale",
    "collection.before-after-and-foreach-mutate",
    "errors.stack-propagation-and-resume",
    "calls.paramarray-and-optional",
    "static.class-and-proc-static",
    "events.withevents-byref-multi",
    "classes.indexed-optional-property",
    "strings.like-charclass-and-escapes",
    "controlflow.select-case-ranges-and-order",
    "arrays.redim-preserve-bounds",
    "types.negative-date-serials",
    "strings.ascw-chrw-signed",
    "classes.implements-polymorphism",
    "controlflow.for-step-and-mutation",
    "errors.cverr-implicit-vs-explicit",
    "calls.paramarray-byref-aliasing",
    "strings.format-custom-and-currency",
    "types.decimal-carry-and-mixed-add",
    "strings.mid-lset-rset-index-once",
    "classes.predeclared-vs-global-scope",
    "compare.option-compare-text-select-like",
    "types.vartype-typename-subtypes",
    "controlflow.for-step-and-bound-once",
    "strings.strconv-and-byte-edges",
    "arrays.lbound-ubound-multidim-and-preserve",
    "calls.recursive-byref-and-optional-missing",
    "errors.nested-on-error-and-exit-sub",
    "math.conversions-overflow-and-bankers",
    "classes.friend-default-and-with-nesting",
    "controlflow.gosub-return-and-nested",
    "strings.format-dates-and-time-tokens",
    "bitwise.imp-eqv-xor-and-nulls",
    "classes.property-set-let-and-nothing",
    "types.currency-boundaries-and-scale",
    "calls.typed-suffix-func-and-rem",
    "types.is-predicates-matrix",
    "math.trig-log-exp-sqr-errors",
    "strings.space-string-split-filter-edges",
    "arrays.redim-and-paramarray-ubound",
    "types.nested-udt-array-fields",
    "strings.format-percent-sci-and-sections",
    "types.date-serial-overflow-and-rollover",
    "classes.implements-and-typeof-poly",
    "controlflow.select-case-strings-and-to",
    "strings.instrrev-and-replace-start-edges",
    "types.fixed-string-udt-and-arrays",
    "errors.resume-retry-and-erl-clear",
    "controlflow.nested-loops-and-exit-scope",
    "math.bankers-rounding-and-ccur-edges",
    "strings.like-wildcards-and-ranges",
    "strings.format-string-at-and-case",
    "arithmetic.currency-overflow-and-div",
    "arrays.option-base-1-and-zero-length",
    "classes.default-member-chain-and-set",
    "calls.named-args-optional-and-byref",
    "types.enum-bitflags-and-negative",
    "errors.err-propagation-and-terminate",
    "controlflow.choose-switch-iif-eval",
    "values.hex-oct-val-and-str-edges",
    "types.udt-nested-byref-and-side-effects",
    "types.udt-array-objects-and-erase",
    "calls.line-number-rem-and-suffix-shadow",
    "arrays.option-base-1-and-split-paramarray",
    "strings.format-edge-patterns",
    "errors.cverr-and-iserror-matrix",
    "classes.property-byref-and-default-chain",
    "types.decimal-mul-div-and-rounding",
    "controlflow.for-each-collection-and-array",
    "calls.byref-array-element-and-paramarray-alias",
    "types.currency-int-div-and-mod",
    "strings.strcomp-and-compare-modes",
    "arrays.multidim-fixed-and-preserve-shrink",
    "classes.withevents-multi-listeners-and-cancel",
    "controlflow.do-while-until-exit-and-goto",
    "calls.optional-defaults-and-ismissing",
    "math.bitwise-shifts-and-eqv-imp-long",
    "strings.format-custom-negative-zero-null",
    "errors.err-raise-in-class-property",
    "types.udt-copy-isolation-and-lset",
    "types.currency-large-binary64-exact",
    "foreach.byref-udt-field-lock-and-unlock",
    "classes.udt-typed-object-byref-and-set",
    "controlflow.inline-rem-after-then-and-else",
    "strings.mid-lset-rset-eval-and-fixed-len",
    "types.with-locks-parent-array",
    "strings.replace-start-count-compare",
    "strings.filter-and-split-edges",
    "strings.like-operator-edges",
    "types.dateadd-datediff-datepart-edges",
    "strings.strconv-and-format-numbers",
    "controlflow.gosub-nested-and-on-error",
    "static.static-array-and-static-proc",
    "classes.implements-typeof-and-callbyname-props",
    "errors.resume-retry-label-and-goto-neg1",
    "types.decimal-arithmetic-and-coercion",
    "arithmetic.null-and-empty-operators",
    "arrays.erase-fixed-vs-dynamic-matrix",
    "arrays.redim-preserve-multidim-and-bounds",
    "bitwise.imp-eqv-xor-null-and-integers",
    "calls.optional-missing-default-and-named",
    "calls.paramarray-empty-nested-and-byref",
    "collection.keys-positioning-and-errors",
    "compare.option-compare-text-matrix",
    "controlflow.for-loop-mutation-and-step",
    "controlflow.select-case-ranges-and-side-effects",
    "errors.nested-handlers-and-bubbling",
    "math.trig-log-exp-sgn-abs-edges",
    "strings.format-sections-and-date-tokens",
    "strings.mid-statement-edges",
}


class TestConformanceCorpusAndBatchPack(unittest.TestCase):
    def test_discovers_all_cases_and_validates_predictions(self) -> None:
        cases = bp.discover_cases(CONFORMANCE_DIR)
        self.assertEqual(len(cases), len(EXPECTED_CASES))

        ids = [c.case_id for c in cases]
        self.assertEqual(len(ids), len(set(ids)), "Duplicate case IDs found")
        self.assertEqual(set(ids), EXPECTED_CASES)
        self.assertEqual(ids, sorted(ids), "Cases must be returned in deterministic sorted order")

        mod_names = [c.entry_module_name for c in cases]
        self.assertEqual(len(mod_names), len(set(m.lower() for m in mod_names)))
        for name in mod_names:
            self.assertLessEqual(len(name), 31)
            self.assertRegex(name, r"^[A-Za-z][A-Za-z0-9_]*$")

        for entry in cases:
            self.assertEqual(entry.prediction["schema"], 1)
            self.assertEqual(entry.prediction["kind"], "prediction")
            self.assertEqual(entry.prediction["case"], entry.case_id)
            self.assertEqual(entry.prediction["outcome"], "returned")
            self.assertEqual(entry.prediction["result"]["type"], "String")
            self.assertEqual(compare.validate_reference_record(entry.prediction), [])

            row_line = f"{entry.case_id}|{entry.prediction['result']['value']}"
            parsed, errors = compare.parse_probe_rows([row_line])
            self.assertEqual(errors, [], f"Prediction row invalid for {entry.case_id}: {row_line!r}")
            self.assertEqual(len(parsed), 1)

            bas_text = entry.bas_paths[0].read_text(encoding="utf-8")
            self.assertIn('Attribute VB_Name = "', bas_text)
            self.assertEqual("Option Explicit" in bas_text, entry.case_id not in WITHOUT_OPTION_EXPLICIT)
            self.assertIn("Public Function Probe() As String", bas_text)

    def test_packs_all_modules_and_batch_runner_into_valid_xlsm(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_xlsm = Path(tmp) / "conformance-batch.xlsm"
            cases = bp.pack_conformance_xlsm(CONFORMANCE_DIR, out_xlsm)
            self.assertEqual(len(cases), len(EXPECTED_CASES))
            self.assertTrue(out_xlsm.is_file())

            with zipfile.ZipFile(out_xlsm, "r") as zf:
                self.assertIn("xl/vbaProject.bin", zf.namelist())
                vba_bin = zf.read("xl/vbaProject.bin")

            parsed = tpx._parse_cfb_v3(vba_bin)
            project_text = parsed["PROJECT"].decode("cp1252")
            self.assertIn("Module=BatchRunner", project_text)

            vba = parsed["VBA"]
            assert isinstance(vba, dict)
            _r1, version, _r2, _r3 = struct.unpack("<HHBH", vba["_VBA_PROJECT"])
            self.assertEqual(version, 0xFFFF)

            runner_src = px.decompress_ovba(vba["BatchRunner"]).decode("cp1252")
            self.assertIn("Public Function RunAll() As String", runner_src)
            dir_raw = px.decompress_ovba(vba["dir"])

            for entry in cases:
                mod = entry.entry_module_name
                self.assertIn(f"Module={mod}", project_text)
                self.assertIn(mod.encode("cp1252"), dir_raw)
                self.assertIn(mod, vba)
                self.assertIn(f'"{entry.case_id}|" & {mod}.Probe() & vbCrLf', runner_src)

                mod_src = px.decompress_ovba(vba[mod]).decode("cp1252")
                self.assertIn(f'Attribute VB_Name = "{mod}"', mod_src)
                self.assertIn("Public Function Probe() As String", mod_src)
                # The repository stores UTF-8 and Office code page 1252.
                original = entry.bas_paths[0].read_text(encoding="utf-8")
                self.assertEqual([c for c in mod_src if c > "\x7f"], [c for c in original if c > "\x7f"])

    def test_rejects_observation_kind_in_prediction_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            case_dir = Path(tmp) / "values" / "bad"
            case_dir.mkdir(parents=True)
            (case_dir / "Case.bas").write_text(
                'Attribute VB_Name = "Case"\nOption Explicit\nPublic Function Probe() As String\n    Probe = "2|1"\nEnd Function\n',
                encoding="utf-8",
            )
            (case_dir / "manifest.toml").write_text(
                'id = "values.bad"\nmodules = ["Case.bas"]\nentry = "Case.Probe"\n'
                'profiles = ["vba71-win64-excel-en-US"]\nstage = "run"\ncapabilities = []\ninstruction_limit = 1000\n',
                encoding="utf-8",
            )
            (case_dir / "prediction.json").write_text(
                json.dumps({
                    "schema": 1,
                    "kind": "observation",
                    "case": "values.bad",
                    "profile": "vba71-win64-excel-en-US",
                    "outcome": "returned",
                    "result": {"type": "String", "value": "2|1"},
                }),
                encoding="utf-8",
            )
            with self.assertRaises(ValueError):
                bp.discover_cases(Path(tmp))


if __name__ == "__main__":
    unittest.main()
