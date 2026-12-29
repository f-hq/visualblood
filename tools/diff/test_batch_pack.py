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
    "arithmetic.abs-sgn-subtype-preservation",
    "arithmetic.bankers-round-0-5",
    "arithmetic.bankers-round-neg-3-5",
    "arithmetic.cint-min-neg-32768",
    "arithmetic.cint-overflow-32768",
    "arithmetic.currency-overflow-and-div",
    "arithmetic.currency-overflow-and-division",
    "arithmetic.currency-overflow-and-scale-edges",
    "arithmetic.currency-precision-and-rounding",
    "arithmetic.decimal-add-sub-mul-div-edges",
    "arithmetic.decimal-extreme-scale-and-round",
    "arithmetic.decimal-precision-and-coercions",
    "arithmetic.div-by-zero-error",
    "arithmetic.empty-in-arithmetic",
    "arithmetic.int-div-round-operands",
    "arithmetic.int-fix-byte-and-date-subtypes",
    "arithmetic.int-fix-round-cint-clng-boundaries",
    "arithmetic.int-vs-fix-negative",
    "arithmetic.integer-div-and-mod-rounding",
    "arithmetic.integer-div-mod-edges",
    "arithmetic.integer-product-overflow",
    "arithmetic.integer-product-unhandled",
    "arithmetic.long-product-widened",
    "arithmetic.longlong-and-longptr-64bit",
    "arithmetic.longlong-bitwise-and-hex",
    "arithmetic.math-functions",
    "arithmetic.mod-and-intdiv-float-rounding",
    "arithmetic.mod-negative-dividend",
    "arithmetic.negation-and-min-int-overflow",
    "arithmetic.null-and-empty-operators",
    "arithmetic.power-edges",
    "arithmetic.rnd-in-expressions",
    "arithmetic.rnd-sequence",
    "arithmetic.round-function",
    "arithmetic.single-vs-double-promotion",
    "arithmetic.unary-minus-exponent",
    "arithmetic.widen-after-product-overflow",
    "arithmetic.zero-div-zero-error",
    "arrays.array-function-and-erase",
    "arrays.as-new-objects",
    "arrays.assign-from-variant-and-split",
    "arrays.erase-fixed-and-dynamic",
    "arrays.erase-fixed-dynamic-and-filter-edges",
    "arrays.erase-fixed-vs-dynamic-matrix",
    "arrays.erase-fixed-vs-dynamic-types",
    "arrays.for-each-array-element",
    "arrays.for-each-locks",
    "arrays.for-each-order",
    "arrays.func-return-array-byref",
    "arrays.in-variants",
    "arrays.inclusive-ubound",
    "arrays.lbound-ubound-multidim-and-preserve",
    "arrays.multi-dimensional",
    "arrays.multidim-fixed-and-preserve-shrink",
    "arrays.multidim-redim-preserve-and-lbound-errors",
    "arrays.negative-lbound",
    "arrays.option-base-1-and-split-paramarray",
    "arrays.option-base-1-and-zero-length",
    "arrays.option-base-1-array-and-split",
    "arrays.option-base-explicit-lbound",
    "arrays.redim-and-paramarray-ubound",
    "arrays.redim-preserve-3d-and-explicit-bounds",
    "arrays.redim-preserve-bounds",
    "arrays.redim-preserve-dimensions",
    "arrays.redim-preserve-multidim-and-bounds",
    "arrays.redim-preserve-multidim-and-bounds-errors",
    "arrays.redim-preserve-single-elem-and-lbound",
    "arrays.redim-udt-array-field",
    "arrays.split-default-delim-and-negative-limit",
    "arrays.ubound-oob-error",
    "bitwise.bool-and-bool",
    "bitwise.bool-and-int",
    "bitwise.byte-boolean-integer-promotion",
    "bitwise.imp-eqv-xor-and-nulls",
    "bitwise.imp-eqv-xor-null-and-integers",
    "bitwise.int-xor-int",
    "bitwise.not-true-bool",
    "bitwise.not-zero-int",
    "bitwise.null-and-false",
    "bitwise.null-with-numbers",
    "calls.byref-aliased-twice",
    "calls.byref-aliasing",
    "calls.byref-array-element-and-paramarray-alias",
    "calls.byref-byval-parens-and-array-element",
    "calls.byref-direct",
    "calls.byval-copy",
    "calls.float-evaluation-order",
    "calls.ismissing",
    "calls.line-number-rem-and-suffix-shadow",
    "calls.named-args-and-optional-omitted-commas",
    "calls.named-args-optional-and-byref",
    "calls.named-library-args",
    "calls.optional-defaults-and-byval-mut",
    "calls.optional-defaults-and-ismissing",
    "calls.optional-ismissing-and-named-skip",
    "calls.optional-missing-default-and-named",
    "calls.optional-parameters",
    "calls.paramarray-and-optional",
    "calls.paramarray-basics",
    "calls.paramarray-byref-aliasing",
    "calls.paramarray-empty-and-byref-writeback",
    "calls.paramarray-empty-byref-and-types",
    "calls.paramarray-empty-nested-and-byref",
    "calls.parenthesized-temp",
    "calls.recursive-byref-and-optional-missing",
    "calls.typed-suffix-func-and-rem",
    "classes.as-new",
    "classes.callbyname",
    "classes.default-member-and-me-identity",
    "classes.default-member-chain-and-set",
    "classes.error-438-and-424",
    "classes.error-91",
    "classes.evaluation-order",
    "classes.failed-initialize",
    "classes.fields-and-references",
    "classes.friend-and-class-enum",
    "classes.friend-default-and-with-nesting",
    "classes.implements-and-typeof-poly",
    "classes.implements-byref-and-member-erase",
    "classes.implements-interface",
    "classes.implements-polymorphism",
    "classes.implements-two-interfaces",
    "classes.implements-typeof-and-callbyname-props",
    "classes.indexed-optional-property",
    "classes.initialize-terminate",
    "classes.late-binding",
    "classes.late-named-args",
    "classes.method-outlives-variable",
    "classes.new-set-is-nothing",
    "classes.optional-members",
    "classes.predeclared-default-instance",
    "classes.predeclared-vs-global-scope",
    "classes.properties",
    "classes.property-byref-and-default-chain",
    "classes.property-get-let-set-indexed",
    "classes.property-indexed-and-default-child",
    "classes.property-returning-array",
    "classes.property-set-let-and-nothing",
    "classes.terminate-order",
    "classes.terminate-while-unwinding",
    "classes.udt-typed-object-byref-and-set",
    "classes.udt-value-copy-and-nested-arrays",
    "classes.variant-default-put",
    "classes.with-blocks",
    "classes.withevents-multi-listeners-and-cancel",
    "collection.add-item-remove",
    "collection.before-after-and-foreach-mutate",
    "collection.case-insensitive-keys-and-positions",
    "collection.collection-before-after-and-key-case",
    "collection.errors",
    "collection.holds-objects",
    "collection.keys-positioning-and-errors",
    "collection.nested-and-default",
    "collection.unicode-and-numeric-keys",
    "compare.like-option-compare-text-and-null",
    "compare.option-compare-binary",
    "compare.option-compare-text",
    "compare.option-compare-text-matrix",
    "compare.option-compare-text-select-like",
    "const.expressions-and-types",
    "const.interleaved-const-enum",
    "const.library-keys-and-texts",
    "const.library-names-declared",
    "const.library-numbers",
    "const.local-hides-module",
    "const.typed-numeric-and-date",
    "const.vba-qualified-and-optional-nothing",
    "control.do-while-until-exit-and-while-wend",
    "control.for-step-zero-and-float-loop",
    "control.gosub-return-and-resume-variants",
    "control.static-locals-and-recursion",
    "controlflow.choose-and-switch",
    "controlflow.choose-switch-iif-eval",
    "controlflow.comment-continuation-and-elseif",
    "controlflow.debug-assert",
    "controlflow.do-loop-until",
    "controlflow.do-while-loop",
    "controlflow.do-while-until-exit-and-goto",
    "controlflow.do-while-until-post-condition",
    "controlflow.for-bounds-eval-once",
    "controlflow.for-each-collection-and-array",
    "controlflow.for-exit-for",
    "controlflow.for-loop-mutation-and-step",
    "controlflow.for-negative-step",
    "controlflow.for-positive-step",
    "controlflow.for-step-and-bound-once",
    "controlflow.for-step-and-mutation",
    "controlflow.for-step-float-and-mutation",
    "controlflow.for-zero-iterations",
    "controlflow.gosub-nested-and-on-error",
    "controlflow.gosub-return-and-doevents",
    "controlflow.gosub-return-and-nested",
    "controlflow.iif",
    "controlflow.iif-eager-eval-and-choose-null",
    "controlflow.inline-rem-after-then-and-else",
    "controlflow.nested-loops-and-exit-scope",
    "controlflow.select-case-is-to-and-shortcircuit",
    "controlflow.select-case-ranges",
    "controlflow.select-case-ranges-and-order",
    "controlflow.select-case-ranges-and-side-effects",
    "controlflow.select-case-strings-and-to",
    "controlflow.select-case-to-is-and-null",
    "controlflow.single-line-if-else",
    "controlflow.then-colon",
    "controlflow.then-colon-single-line",
    "dates.cdate-isdate-and-time-boundaries",
    "dates.date-arithmetic-and-cdate-strings",
    "dates.dateadd-month-end-and-serial",
    "dates.datediff-week-boundaries",
    "dates.datepart-and-datediff-calendar-boundaries",
    "dates.dateserial-timeserial-and-weekday-edges",
    "dates.dateserial-timeserial-rollover-and-diff",
    "dates.weekday-and-monthname-names",
    "defaults.members-with-arguments",
    "defaults.value-of-an-object",
    "errors.cverr-and-iserror-matrix",
    "errors.cverr-implicit-vs-explicit",
    "errors.cverr-values",
    "errors.err-as-errobject-arg",
    "errors.err-clear-resets",
    "errors.err-clear-resume-and-exit-sub",
    "errors.err-description-fn",
    "errors.err-lastdllerror-and-call-raise",
    "errors.err-propagation-and-terminate",
    "errors.err-property-assign",
    "errors.err-raise-custom",
    "errors.err-raise-help-fields",
    "errors.err-raise-in-class-property",
    "errors.error-zero-arg-and-erl",
    "errors.line-number-and-named-label",
    "errors.nested-handlers-and-bubbling",
    "errors.nested-on-error-and-exit-sub",
    "errors.on-error-goto-0-and-err-clear-on-exit",
    "errors.on-error-goto-label",
    "errors.option-base-1-default",
    "errors.raise-keeps-details",
    "errors.redim-preserve-keeps-data",
    "errors.resume-and-goto-neg1",
    "errors.resume-next-bubble-and-goto-minus-one",
    "errors.resume-next-continues",
    "errors.resume-next-failed-case",
    "errors.resume-next-failed-do",
    "errors.resume-next-failed-for",
    "errors.resume-next-failed-if",
    "errors.resume-next-failed-select",
    "errors.resume-next-nested-and-clear",
    "errors.resume-retry-and-erl-clear",
    "errors.resume-retry-label-and-goto-neg1",
    "errors.stack-propagation-and-resume",
    "events.lifetime-and-errors",
    "events.listeners-change-inside",
    "events.order-and-arguments",
    "events.withevents-byref-multi",
    "foreach.arrays",
    "foreach.byref-udt-field-lock-and-unlock",
    "foreach.collection-changes",
    "foreach.custom-enumerator",
    "foreach.errors",
    "foreach.objects-and-nesting",
    "math.bankers-rounding-and-ccur-edges",
    "math.bitwise-shifts-and-eqv-imp-long",
    "math.choose-switch-iif-and-partition",
    "math.conversions-overflow-and-bankers",
    "math.financial-functions",
    "math.mirr-partition-cvdate",
    "math.partition-and-choose-switch",
    "math.trig-log-exp-sgn-abs-edges",
    "math.trig-log-exp-sqr-errors",
    "modules.names-across-modules",
    "modules.non-ascii-identifiers",
    "modules.option-private-module",
    "modules.project-qualified-and-shadowing",
    "modules.type-suffixes-and-brackets",
    "modules.unicode-identifiers",
    "modules.unicode-identifiers-collision",
    "modules.variables-persist",
    "profile.cond-chain-and-cmp-aliases",
    "profile.conditional-compilation",
    "profile.long-long",
    "static.class-and-proc-static",
    "static.keeps-values",
    "static.objects-and-arrays",
    "static.static-array-and-static-proc",
    "strings.asc-ascw-chr-chrw-and-ascb",
    "strings.ascw-chrw-signed",
    "strings.byte-array-string-roundtrip",
    "strings.byte-string-functions",
    "strings.chr-asc",
    "strings.chr-chrw-asc-ascw-unicode",
    "strings.concat-amp",
    "strings.concat-vs-plus",
    "strings.dollar-aliases-and-lenb",
    "strings.double-text-digits",
    "strings.filter-and-split-edges",
    "strings.filter-function",
    "strings.fixed-length-strings",
    "strings.format-custom-and-currency",
    "strings.format-custom-negative-zero-null",
    "strings.format-custom-numbers-and-zero",
    "strings.format-dates",
    "strings.format-dates-and-quarters-weeks",
    "strings.format-dates-and-time-tokens",
    "strings.format-edge-patterns",
    "strings.format-helpers",
    "strings.format-helpers-rounding",
    "strings.format-large-and-wide-decimals",
    "strings.format-literals-and-tokens",
    "strings.format-numbers",
    "strings.format-percent-sci-and-sections",
    "strings.format-scaling-and-literals",
    "strings.format-sections-and-date-tokens",
    "strings.format-sections-and-nulls",
    "strings.format-string-at-and-case",
    "strings.format-string-patterns",
    "strings.format-strings-and-case-markers",
    "strings.hex-function",
    "strings.instr-basic",
    "strings.instr-compare",
    "strings.instr-empty-and-like-edges",
    "strings.instr-instrrev-and-replace-edges",
    "strings.instr-instrrev-replace-edges",
    "strings.instr-instrrev-text-and-edge-starts",
    "strings.instrrev-and-replace-start-edges",
    "strings.instrrev-strreverse",
    "strings.left-right-mid",
    "strings.like-bracket-and-bang-edges",
    "strings.like-charclass-and-escapes",
    "strings.like-operator-edges",
    "strings.like-patterns",
    "strings.like-wildcards-and-ranges",
    "strings.like-wildcards-charlists-and-escape",
    "strings.lset-rset-mid-eval-once",
    "strings.mid-lset-rset-eval-and-fixed-len",
    "strings.mid-lset-rset-index-once",
    "strings.mid-statement",
    "strings.mid-statement-bounds-and-empty",
    "strings.mid-statement-edge-cases",
    "strings.mid-statement-edges",
    "strings.monthname-weekdayname",
    "strings.null-amp-null",
    "strings.null-amp-string",
    "strings.oct-function",
    "strings.option-compare-text-funcs",
    "strings.replace-edge-cases",
    "strings.replace-start-count-compare",
    "strings.space-string-split-filter-edges",
    "strings.space-trim-lcase-ucase-and-len",
    "strings.split-join",
    "strings.split-join-filter-edges",
    "strings.str-number-spacing",
    "strings.strcomp-and-compare-modes",
    "strings.strcomp-function",
    "strings.strcomp-text-vs-binary-and-null",
    "strings.strconv-and-byte-edges",
    "strings.strconv-and-format-numbers",
    "strings.strconv-and-split-join-filter-edges",
    "strings.strconv-cases-and-byte-arrays",
    "strings.strconv-empty-and-unicode-bytes",
    "strings.strconv-function",
    "strings.string-repeat",
    "strings.trim-spaces-only",
    "strings.ucase-lcase",
    "strings.ucase-lcase-letters",
    "strings.val-and-instrrev-edges",
    "strings.val-function",
    "strings.val-hex-oct-whitespace-and-overflow",
    "strings.vba-qualified-dollar-funcs",
    "strings.vba-submodule-qualifiers",
    "types.bracketed-hidden-enum-const",
    "types.byte-arithmetic",
    "types.byte-arrays",
    "types.byte-basics",
    "types.cbyte-cint-clng-bankers-rounding",
    "types.cdec-boundaries",
    "types.currency-arithmetic",
    "types.currency-basics",
    "types.currency-boundaries-and-scale",
    "types.currency-int-div-and-mod",
    "types.currency-large-binary64-exact",
    "types.cverr-propagation-and-iserror",
    "types.date-add",
    "types.date-basics",
    "types.date-diff-and-part",
    "types.date-isdate-cstr",
    "types.date-part-add-diff-weeks",
    "types.date-serial-and-parts",
    "types.date-serial-overflow-and-rollover",
    "types.dateadd-datediff-datepart-edges",
    "types.datediff-wide-and-overflow",
    "types.decimal-arithmetic-and-coercion",
    "types.decimal-arithmetic-and-compare",
    "types.decimal-carry-and-mixed-add",
    "types.decimal-mixed-and-scale",
    "types.decimal-mul-div-and-rounding",
    "types.deftype-directives",
    "types.enum-basics",
    "types.enum-bitflags-and-negative",
    "types.enum-flags-negative-and-default-steps",
    "types.fixed-string-lset-rset-and-pad",
    "types.fixed-string-udt-and-arrays",
    "types.is-predicates-matrix",
    "types.len-udt",
    "types.lset-rset-and-weekday",
    "types.lset-rset-fixed-strings-and-udt-copy",
    "types.negative-date-serials",
    "types.nested-udt-array-fields",
    "types.redim-declared-udt-and-enum",
    "types.timevalue-datevalue",
    "types.udt-array-objects-and-erase",
    "types.udt-arrays",
    "types.udt-basics",
    "types.udt-byref-byval",
    "types.udt-copy-isolation-and-lset",
    "types.udt-keyword-field",
    "types.udt-nested-byref-and-side-effects",
    "types.udt-with-block",
    "types.variant-empty-null-coercions",
    "types.vartype-typename-and-is-predicates",
    "types.vartype-typename-matrix",
    "types.vartype-typename-subtypes",
    "types.vba-builtin-enums",
    "types.with-locks-parent-array",
    "values.cbyte-ccur-cdate",
    "values.empty-add",
    "values.empty-string-subtype",
    "values.false-and-not",
    "values.hex-oct-val-and-str-edges",
    "values.isnumeric-function",
    "values.len-numeric-types",
    "values.library-result-types",
    "values.null-add",
    "values.rgb-and-qbcolor",
    "values.round-2-5",
    "values.round-3-5",
    "values.round-neg-2-5",
    "values.round-vs-fix-int",
    "values.single",
    "values.true-as-integer",
    "values.uninitialized-empty",
    "values.variant-compare-types",
    "arithmetic.currency-scale-and-max-overflow",
    "arithmetic.decimal-edge-rounding-and-div",
    "arithmetic.longlong-bitwise-and-mod",
    "arrays.filter-split-join-edge-delimiters",
    "arrays.redim-preserve-negative-bounds-and-err",
    "arrays.udt-nested-fixed-and-dynamic-copy",
    "calls.byref-coercion-temp-vs-exact",
    "classes.default-member-chain-and-collection-keys",
    "classes.implements-property-let-get-and-nothing",
    "classes.late-bound-paramarray-and-optional",
    "controlflow.for-each-collection-remove-and-array-order",
    "controlflow.select-case-to-is-and-strings",
    "dates.dateadd-datediff-leap-year-and-neg",
    "dates.format-date-tokens-and-quarter",
    "errors.err-paren-call-and-late-raise",
    "math.trig-log-exp-sgn-and-round-edges",
    "strings.format-custom-sections-and-literals",
    "strings.like-quantifiers-and-negated-ranges",
    "strings.strconv-wide-and-unicode-byte-array",
    "types.vartype-typename-and-isnull-isempty-matrix",
    "arithmetic.decimal-neg-cmp-and-mod-intdiv",
    "arithmetic.single-precision-ops-and-coercions",
    "arrays.erase-fixed-strings-and-dynamic-ubound",
    "arrays.paramarray-byref-mutation-and-empty",
    "calls.optional-defaults-all-types-and-named",
    "classes.callbyname-all-four-modes",
    "classes.property-default-indexed-let-get",
    "classes.withevents-rebind-and-nothing",
    "controlflow.gosub-nested-return-and-goto",
    "controlflow.with-nested-three-deep-and-exit",
    "dates.cdate-iso-and-timevalue-edges",
    "dates.dateadd-interval-all-units",
    "errors.cverr-in-array-and-collection-and-select",
    "errors.resume-next-in-called-proc-isolation",
    "math.financial-edge-cases-due-and-zero",
    "strings.ascw-chrw-surrogate-and-bmp",
    "strings.format-string-at-amp-gt-lt",
    "strings.mid-lset-rset-unicode-and-overflow",
    "strings.val-scientific-hex-oct-signs",
    "types.static-local-vars-and-arrays",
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
