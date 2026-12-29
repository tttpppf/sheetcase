"""Run numeric what-if checks against a local, trusted XLSX worksheet."""

import argparse
import json
import math
import re
import sys
import warnings
from importlib.metadata import version
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile

from defusedxml.common import DefusedXmlException
from formualizer import Workbook
from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.utils.exceptions import InvalidFileException


def number(value):
    if type(value) not in (float, int) or not math.isfinite(value):
        raise ValueError(f"expected a finite number, got {value!r}")
    return value


def cells(spec):
    if not re.fullmatch(
        r"[A-Z]{1,3}[1-9][0-9]{0,4}(:[A-Z]{1,3}[1-9][0-9]{0,4})?", spec
    ):
        raise ValueError(f"expected A1 or A1:B2, got {spec!r}")
    x, y, X, Y = range_boundaries(spec)
    if x > X or y > Y or X > 256 or Y > 10000 or (X - x + 1) * (Y - y + 1) > 10000:
        raise ValueError(f"invalid or oversized range {spec}")
    return [(r, c) for r in range(y, Y + 1) for c in range(x, X + 1)]


def address(rc):
    return f"{get_column_letter(rc[1])}{rc[0]}"


def validate_formula(text):
    try:
        tokenizer = Tokenizer(text)
    except IndexError as exc:
        raise ValueError("unmatched closing delimiter in formula") from exc
    if tokenizer.token_stack:
        raise ValueError("unclosed delimiter in formula")
    for t in tokenizer.items:
        if t.type == "OPERAND" and t.subtype == "RANGE":
            cells(t.value.replace("$", "").upper())
        elif t.type == "OPERAND" and t.subtype == "NUMBER":
            number(float(t.value))
        elif (
            (
                t.type == "FUNC"
                and t.subtype == "OPEN"
                and t.value.upper() in {"SUM(", "MAX(", "MIN(", "ROUND(", "ROUNDUP("}
            )
            or t.type in {"PAREN", "WHITE-SPACE"}
            or (t.type == "FUNC" and t.subtype == "CLOSE")
            or t.type in {"OPERATOR-INFIX", "OPERATOR-PREFIX", "SEP"}
            and t.value
            in {
                "+",
                "-",
                "*",
                "/",
                "^",
                ",",
            }
        ):
            continue
        else:
            raise ValueError(f"unsupported formula token {t.value!r}")


def read_model(file, sheet):
    if file.suffix.lower() != ".xlsx" or file.stat().st_size > 5_000_000:
        raise ValueError("use a trusted .xlsx of at most 5 MB")
    with ZipFile(file) as z:
        if sum(a.file_size for a in z.infolist()) > 20_000_000:
            raise ValueError("uncompressed workbook exceeds 20 MB")
        if any(
            "vbaProject" in p
            or p.startswith(("xl/externalLinks/", "xl/connections", "xl/queryTables/"))
            for p in z.namelist()
        ):
            raise ValueError("macros, data connections and external links unsupported")
    book = load_workbook(file, read_only=True, keep_links=False)
    values, formulas = {}, {}
    try:
        if sheet not in book.sheetnames:
            raise ValueError(f"missing sheet {sheet!r}")
        src = book[sheet]
        if (
            not src.max_row
            or not src.max_column
            or src.max_row > 10000
            or src.max_column > 256
            or src.max_row * src.max_column > 30000
        ):
            raise ValueError(
                "need a sheet with known dimensions of at most 30,000 cells, 10,000 rows and 256 columns"
            )
        for row in src:
            for cell in row:
                if cell.value is None:
                    continue
                rc = (cell.row, cell.column)
                if cell.data_type == "f" and isinstance(cell.value, str):
                    validate_formula(cell.value)
                    formulas[rc] = cell.value
                elif cell.data_type == "n":
                    values[rc] = number(cell.value)
                elif cell.data_type in {"s", "inlineStr"}:
                    values[rc] = cell.value
                else:
                    raise ValueError(
                        f"unsupported cell {cell.coordinate} of type {cell.data_type}"
                    )
    finally:
        book.close()
    return values, formulas


def evaluate(model, output, updates):
    values, formulas = model
    wb = Workbook()
    sh = wb.sheet("Model")
    for rc, val in values.items():
        sh.set_value(*rc, updates.get(rc, val))
    for rc, text in formulas.items():
        sh.set_formula(*rc, text[1:])
    return number(wb.evaluate_cell("Model", *output))


def run(args):
    model = read_model(args.file, args.sheet)
    reference = read_model(args.reference, args.sheet) if args.reference else None
    return verify(model, reference, args)


def verify(test, ref, args):
    inputs = cells(args.inputs)
    out = cells(args.output)
    if len(out) != 1 or len(inputs) > 100 or out[0] in inputs:
        raise ValueError("select 1 to 100 inputs and one separate output")
    out = out[0]
    if number(args.step) == 0 or number(args.tol) < 0:
        raise ValueError("require a nonzero step and nonnegative absolute tolerance")
    for rc in inputs:
        for model in [test, ref] if ref else [test]:
            if rc not in model[0]:
                raise ValueError(
                    f"{address(rc)} must be a populated numeric literal in each workbook"
                )
            number(model[0][rc])
        if ref and test[0][rc] != ref[0][rc]:
            raise ValueError(f"mismatched starting values at {address(rc)}")
    base = evaluate(test, out, {})
    expected_base = evaluate(ref, out, {}) if ref else base
    errors = []
    if abs(base - expected_base) > args.tol:
        errors.append({"input": None, "expected": expected_base, "actual": base})
    for rc in inputs:
        old = test[0][rc]
        new = number(old + args.step)
        if float(old) == float(new) or abs((new - old) - args.step) > args.tol:
            raise ValueError(f"step loses precision at {address(rc)}")
        changed = {rc: new}
        expect = (
            evaluate(ref, out, changed)
            if ref
            else number(base + number(args.expect_change))
        )
        if not ref and (
            abs((expect - base) - args.expect_change) > args.tol
            or (args.expect_change != 0 and expect == base)
        ):
            raise ValueError("expected change too small for output precision")
        actual = evaluate(test, out, changed)
        # Large totals can absorb the entire edit, even when the formula includes it.
        if (out in test[1] and actual == base and math.ulp(base) >= abs(args.step)) or (
            ref
            and out in ref[1]
            and expect == expected_base
            and math.ulp(expected_base) >= abs(args.step)
        ):
            raise ValueError(
                "input step too small to resolve an unchanged formula output"
            )
        error = actual - expect if ref else (actual - base) - args.expect_change
        if abs(error) > args.tol:
            errors.append(
                {
                    "input": address(rc),
                    "before": old,
                    "after": new,
                    "expected": expect,
                    "actual": actual,
                }
            )
    return {
        "status": "fail" if errors else "pass",
        "engine": "formualizer " + version("formualizer"),
        "sheet": args.sheet,
        "output": args.output,
        "formula": test[1].get(out),
        "baseline": base,
        "edits": len(inputs),
        "failures": errors,
    }


def redact(result):
    if result["status"] == "inconclusive":
        return {
            "status": "inconclusive",
            "reason": "Cannot verify. Run locally without --redact for details.",
        }
    return {
        "status": result["status"],
        "edits": result["edits"],
        "failures": [{"input": f["input"]} for f in result["failures"]],
    }


MODEL_ERRORS = (
    OSError,
    ValueError,
    BadZipFile,
    InvalidFileException,
    ParseError,
    KeyError,
    TokenizerError,
    ArithmeticError,
    RuntimeError,
    DefusedXmlException,
)


class Parser(argparse.ArgumentParser):
    def error(self, message):
        if "--redact" in sys.argv[1:]:
            self.exit(2, "Invalid SheetCase arguments. See sheetcase --help.\n")
        super().error(message)


def main():
    p = Parser(description=__doc__, allow_abbrev=False)
    p.add_argument("--version", action="version", version="%(prog)s 0.1.0")
    p.add_argument(
        "--redact", action="store_true", help="omit workbook data and error details"
    )
    p.add_argument("file", type=Path)
    p.add_argument("--sheet", required=True)
    p.add_argument(
        "--inputs",
        required=True,
        help="A1 range, each numeric input is changed separately",
    )
    p.add_argument("--output", required=True)
    p.add_argument("--step", required=True, type=float)
    p.add_argument("--tol", type=float, default=1e-7)
    g = p.add_mutually_exclusive_group(required=True)
    g.add_argument(
        "--expect-change",
        type=float,
        help="expected output delta for each individual input edit",
    )
    g.add_argument(
        "--reference",
        type=Path,
        help="known-good workbook with the same sheet and addresses",
    )
    args = p.parse_args()
    try:
        with warnings.catch_warnings():
            if args.redact:
                warnings.simplefilter("error", UserWarning)
            result = run(args)
    except (*MODEL_ERRORS, UserWarning) as exc:
        result = {"status": "inconclusive", "reason": str(exc)}
        print(json.dumps(redact(result) if args.redact else result))
        return 2
    print(json.dumps(redact(result) if args.redact else result, allow_nan=False))
    return int(bool(result["failures"]))


if __name__ == "__main__":
    sys.exit(main())
