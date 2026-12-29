"""End-to-end checks for the local workbook CLI."""

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"
GOOD = EXAMPLES / "ok.xlsx"
MISSED = EXAMPLES / "miss.xlsx"
FIXED = EXAMPLES / "fixed-number.xlsx"


class CliTests(unittest.TestCase):
    def workbook(self, **values):
        directory = self.enterContext(tempfile.TemporaryDirectory())
        path = Path(directory) / "model.xlsx"
        book = Workbook()
        try:
            book.active.title = "Quote"
            for cell, value in values.items():
                book.active[cell] = value
            book.save(path)
        finally:
            book.close()
        return path

    def check(
        self,
        path,
        status,
        *,
        sheet="Quote",
        inputs="B3:B7",
        output="B9",
        step=7,
        delta=7,
        reference=None,
        tol=None,
        redact=False,
    ):
        command = [
            sys.executable,
            "-m",
            "sheetcase",
            str(path),
            "--sheet",
            sheet,
            "--inputs",
            inputs,
            "--output",
            output,
            "--step",
            str(step),
        ]
        if reference is None:
            command.extend(["--expect-change", str(delta)])
        else:
            command.extend(["--reference", str(reference)])
        if tol is not None:
            command.extend(["--tol", str(tol)])
        if redact:
            command.append("--redact")

        result = subprocess.run(command, capture_output=True, text=True, check=False)
        code = {"pass": 0, "fail": 1, "inconclusive": 2}[status]
        self.assertEqual(result.returncode, code, result.stderr or result.stdout)
        self.assertEqual(result.stderr, "")
        report = json.loads(result.stdout)
        self.assertEqual(report["status"], status)
        if status == "inconclusive" and not redact:
            self.assertTrue(report["reason"])
        return report

    def test_all_five_edits_pass_with_negative_step(self):
        report = self.check(GOOD, "pass", step=-7, delta=-7)
        self.assertEqual(report["baseline"], 420)
        self.assertEqual(report["formula"], "=SUM(B3:B7)")
        self.assertEqual(report["edits"], 5)
        self.assertEqual(report["failures"], [])

    def test_omitted_zero_is_visible_only_after_edit(self):
        before = MISSED.read_bytes(), GOOD.read_bytes()
        report = self.check(MISSED, "fail", reference=GOOD)
        self.assertEqual(report["baseline"], 420)
        self.assertEqual(
            report["failures"],
            [{"input": "B7", "before": 0, "after": 7, "expected": 427, "actual": 420}],
        )
        self.assertEqual((MISSED.read_bytes(), GOOD.read_bytes()), before)

    def test_fixed_number_fails_every_edit(self):
        report = self.check(FIXED, "fail")
        self.assertIsNone(report["formula"])
        self.assertEqual(
            [f["input"] for f in report["failures"]], ["B3", "B4", "B5", "B6", "B7"]
        )
        for failure in report["failures"]:
            self.assertEqual(failure["expected"], 427)
            self.assertEqual(failure["actual"], 420)

    def test_reference_recalculates_each_input_independently(self):
        reference = self.workbook(B3=2, B4=3, B9="=B3*B4")
        candidate = self.workbook(B3=2, B4=3, B9="=B3+B4+1")
        report = self.check(
            candidate, "fail", reference=reference, inputs="B3:B4", step=1
        )
        self.assertEqual(report["baseline"], 6)
        self.assertEqual(
            [(f["input"], f["expected"], f["actual"]) for f in report["failures"]],
            [("B3", 9, 7), ("B4", 8, 7)],
        )
        self.check(reference, "pass", reference=reference, inputs="B3:B4", step=1)

    def test_redaction_preserves_baseline_failure_when_edit_matches(self):
        ref = self.workbook(B3=5, B9="=B3")
        path = self.workbook(B3=5, B9="=MAX(B3,10)")
        report = self.check(path, "fail", inputs="B3", reference=ref, redact=True)
        self.assertEqual(
            report, {"status": "fail", "edits": 1, "failures": [{"input": None}]}
        )

    def test_redaction_omits_workbook_data_and_formula(self):
        report = self.check(MISSED, "fail", redact=True)
        self.assertEqual(
            report, {"status": "fail", "edits": 5, "failures": [{"input": "B7"}]}
        )
        report = self.check(GOOD, "pass", redact=True)
        self.assertEqual(report, {"status": "pass", "edits": 5, "failures": []})

    def test_redaction_hides_sensitive_error_details(self):
        report = self.check(GOOD, "inconclusive", sheet="Private Sheet", redact=True)
        self.assertNotIn("Private Sheet", json.dumps(report))
        report = self.check(GOOD, "inconclusive", inputs="A3", redact=True)
        self.assertNotIn("Room", json.dumps(report))

    def test_rectangular_range_and_inclusive_absolute_tolerance(self):
        path = self.workbook(A1=1, A2=2, B1=3, B2=4, B9="=SUM($A$1:$B$2)")
        options = {"inputs": "A1:B2", "step": 0.5, "delta": 0.375}
        report = self.check(path, "pass", tol=0.125, **options)
        self.assertEqual(report["edits"], 4)
        report = self.check(path, "fail", tol=0.124, **options)
        self.assertEqual(len(report["failures"]), 4)

    def test_mismatched_reference_start_is_inconclusive(self):
        ref = self.workbook(B3=231, B9="=B3")
        report = self.check(GOOD, "inconclusive", inputs="B3", reference=ref)
        self.assertIn("B3", report["reason"])

    def test_unrepresentable_output_change_cannot_pass(self):
        path = self.workbook(B3=1, B9=1e20)
        self.check(path, "inconclusive", inputs="B3", step=1, delta=1, tol=0)
        self.check(path, "pass", inputs="B3", step=1, delta=0, tol=0)

    def test_invalid_ranges_and_numeric_parameters_are_inconclusive(self):
        for options in (
            {"inputs": "B3:B9"},
            {"inputs": "B7:B3"},
            {"inputs": "B3:B103"},
            {"inputs": "B8"},
            {"inputs": "A3"},
            {"output": "B8:B9"},
            {"step": 0},
            {"step": 1e-30},
            {"delta": "nan"},
            {"tol": -1},
            {"tol": "inf"},
        ):
            with self.subTest(options=options):
                self.check(GOOD, "inconclusive", **options)

    def test_unsupported_or_unevaluable_cells_are_inconclusive(self):
        for output in ("=Other!B3", "=1/B3", True, None):
            with self.subTest(output=output):
                path = self.workbook(B3=0, B9=output)
                self.check(path, "inconclusive", inputs="B3")

    def test_rounded_step_or_unobservable_change_never_passes(self):
        for left, right, step, delta in (
            (0, 1e16, 1, 0),
            (1e16, 0, 1.5, 2),
            (1e16, 0, 2, 1.5),
        ):
            with self.subTest(left=left, right=right, step=step, delta=delta):
                path = self.workbook(B3=left, B4=right, B9="=SUM(B3:B4)")
                self.check(path, "inconclusive", inputs="B3", step=step, delta=delta)

    def test_invalid_option_redaction(self):
        r = subprocess.run(
            [
                sys.executable,
                "-m",
                "sheetcase",
                "--redact",
                str(GOOD),
                "--step",
                "Private entry",
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(r.returncode, 2)
        self.assertNotIn("Private entry", r.stderr + r.stdout)

    def test_malformed_formulas_never_look_like_mismatches(self):
        for formula in ("=B3+B4)", "=SUM(B3:B4", "=SUM(B3:B4))", "=B3 +"):
            with self.subTest(formula=formula):
                path = self.workbook(B3=5, B4=2, B9=formula)
                self.check(
                    path, "inconclusive", inputs="B3", step=1, delta=1, redact=True
                )
