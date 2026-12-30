"""Check a small, trusted local XLSX file. Only return redacted results."""

import argparse
import json
import math
import operator
import re
import sys
import zlib
from decimal import ROUND_HALF_UP, ROUND_UP, Decimal
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZIP_STORED, BadZipFile, ZipFile

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "{http://schemas.openxmlformats.org/package/2006/relationships}"
TEXT = object()
NUMBER = r"(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?"
ADDRESS = r"\$?[A-Z]{1,3}\$?[1-9][0-9]{0,4}"


def require(condition, message):
    if not condition:
        raise ValueError(message)


def finite(value):
    require(math.isfinite(value), "nonfinite value")
    return value


def position(key):
    match = re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]{0,4})", key)
    require(match, "invalid address")
    col = 0
    for letter in match[1]:
        col = col * 26 + ord(letter) - 64
    row = int(match[2])
    require(col <= 256 and row <= 10000, "address out of bounds")
    return row, col


def column(n):
    prefix, last = divmod(n - 1, 26)
    return (column(prefix) if prefix else "") + chr(65 + last)


def cells(spec, limit):
    first, sep, last = spec.partition(":")
    y, x = position(first)
    bottom, right = position(last) if sep else (y, x)
    require(y <= bottom and x <= right, "reversed range")
    require((bottom - y + 1) * (right - x + 1) <= limit, "oversized range")
    return [
        column(c) + str(r) for r in range(y, bottom + 1) for c in range(x, right + 1)
    ]


def xml(book, name):
    raw = book.read(name).decode("utf-8-sig")
    require("\x00" not in raw and "<!DOCTYPE" not in raw, "unsupported XML")
    return ElementTree.fromstring(raw)


def date_styles(book):
    if "xl/styles.xml" not in book.namelist():
        return set()
    styles = xml(book, "xl/styles.xml")
    custom = {
        int(fmt.attrib["numFmtId"]): fmt.attrib["formatCode"]
        for fmt in styles.findall(f"{MAIN}numFmts/{MAIN}numFmt")
    }
    dates = set()
    for index, xf in enumerate(styles.findall(f"{MAIN}cellXfs/{MAIN}xf")):
        fmt = int(xf.get("numFmtId", "0"))
        raw = custom.get(fmt, "")
        code = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]', "", raw)
        if (
            14 <= fmt <= 22
            or 27 <= fmt <= 36
            or 45 <= fmt <= 47
            or 50 <= fmt <= 58
            or re.search(r"\[(?:hh?|mm?|ss?)\]", raw, re.IGNORECASE)
            or re.search("[ydhsm]", code, re.IGNORECASE)
        ):
            dates.add(index)
    return dates


def worksheet(book, name):
    parts = book.infolist()
    require(
        len(parts) <= 512 and len(set(book.namelist())) == len(parts), "invalid archive"
    )
    require(
        sum(p.file_size for p in parts) <= 20_000_000, "expanded size exceeds 20 MB"
    )
    for part in parts:
        require(
            part.compress_type in (ZIP_STORED, ZIP_DEFLATED) and not part.flag_bits & 1,
            "unsupported ZIP entry",
        )
        require(
            not re.search(
                r"vbaProject|^xl/(externalLinks|connections|queryTables|macrosheets)",
                part.filename,
                re.IGNORECASE,
            ),
            "external data or macros",
        )
    workbook = xml(book, "xl/workbook.xml")
    sheets = [
        s
        for s in workbook.findall(f"{MAIN}sheets/{MAIN}sheet")
        if s.get("name") == name
    ]
    require(len(sheets) == 1, "missing or duplicate sheet")
    key = sheets[0].attrib[f"{{{REL}}}id"]
    links = xml(book, "xl/_rels/workbook.xml.rels")
    matches = [
        rel for rel in links.findall(PACKAGE + "Relationship") if rel.get("Id") == key
    ]
    require(len(matches) == 1, "invalid worksheet relationship")
    link = matches[0]
    require(
        link.get("Type") == REL + "/worksheet"
        and link.get("TargetMode", "Internal") == "Internal",
        "expected internal worksheet",
    )
    target = link.attrib["Target"]
    require(
        re.fullmatch(r"(?:/xl/)?worksheets/[\w.-]+\.xml", target),
        "unsupported worksheet path",
    )
    return xml(book, target[1:] if target.startswith("/") else "xl/" + target)


def read_model(path, sheet):
    require(
        path.suffix.lower() == ".xlsx"
        and path.is_file()
        and path.stat().st_size <= 5_000_000,
        "expected a small local XLSX",
    )
    with ZipFile(path) as book:
        source = worksheet(book, sheet)
        dates = date_styles(book)
    grids = source.findall(MAIN + "sheetData")
    require(len(grids) == 1, "expected one cell grid")
    model = {}
    rows = cols = 0
    for cell in grids[0].iterfind(f"{MAIN}row/{MAIN}c"):
        key = cell.attrib["r"]
        row, col = position(key)
        rows, cols = max(row, rows), max(col, cols)
        require(
            rows * cols <= 30_000 and key not in model,
            "oversized grid or duplicate cell",
        )
        formula = cell.find(MAIN + "f")
        value = cell.findtext(MAIN + "v")
        if formula is not None:
            require(
                formula.get("t", "normal") == "normal" and formula.text,
                "unsupported formula type",
            )
        kind = cell.get("t", "n")
        if kind in ("s", "inlineStr") and formula is None:
            model[key] = TEXT
            continue
        require(
            kind == "n" and int(cell.get("s", "0")) not in dates,
            "unsupported cell type",
        )
        if formula is not None:
            # Never use the cached result of a formula.
            model[key] = formula.text
        elif value:
            require(
                re.fullmatch("[+-]?" + NUMBER, value.strip()), "invalid numeric literal"
            )
            model[key] = finite(float(value))
        else:
            model[key] = None
    return model


TOKEN = re.compile(rf"{ADDRESS}|{NUMBER}|[A-Z]+|[-+*/^(),:]")
OPERATORS = {
    "+": (1, operator.add),
    "-": (1, operator.sub),
    "*": (2, operator.mul),
    "/": (2, operator.truediv),
    "^": (3, math.pow),
}


def tokens(text):
    require(text.isascii() and len(text) <= 8192, "unsupported formula")
    text = text.strip().upper()
    pos = 0
    result = []
    while pos < len(text):
        match = TOKEN.match(text, pos)
        require(match, "unsupported formula token")
        result.append(match[0].replace("$", ""))
        pos = match.end()
        while pos < len(text) and text[pos].isspace():
            pos += 1
    return result + ["", ""]


class Formula:
    """Parse only numeric expressions. Workbook text is never executed."""

    def __init__(self, parts, lookup):
        self.parts = parts
        self.lookup = lookup
        self.index = 0

    def take(self, expected=None):
        part = self.parts[self.index]
        require(part and (expected is None or part == expected), "unexpected token")
        self.index += 1
        return part

    def expression(self, minimum=1):
        item = self.take()
        if item in ("+", "-"):
            value = self.expression(4) * (-1 if item == "-" else 1)
        elif item == "(":
            value = self.expression()
            self.take(")")
        elif re.fullmatch(NUMBER, item):
            value = finite(float(item))
        elif re.fullmatch(ADDRESS, item):
            value = self.lookup(item)
        else:
            value = self.function(item)

        while self.parts[self.index] in OPERATORS:
            priority, apply = OPERATORS[self.parts[self.index]]
            if priority < minimum:
                break
            self.take()
            right = self.expression(priority + 1)
            require(
                apply is not math.pow or value != 0 or right != 0, "undefined power"
            )
            value = finite(apply(value, right))
        return value

    def function(self, name):
        self.take("(")
        if name in ("ROUND", "ROUNDUP"):
            value = self.expression()
            self.take(",")
            digits = self.expression()
            self.take(")")
            require(
                digits == int(digits) and abs(digits) <= 15, "unsupported precision"
            )
            mode = ROUND_UP if name == "ROUNDUP" else ROUND_HALF_UP
            scale = Decimal(1).scaleb(-int(digits))
            return finite(float(Decimal(str(value)).quantize(scale, rounding=mode)))
        require(name in ("SUM", "MIN", "MAX"), "unsupported function")
        values = []
        while True:
            if self.parts[self.index + 1] == ":":
                first = self.take()
                self.take(":")
                refs = cells(first + ":" + self.take(), 10000)
            elif re.fullmatch(ADDRESS, self.parts[self.index]) and self.parts[
                self.index + 1
            ] in (",", ")"):
                refs = [self.take()]
            else:
                refs = []
                values.append(self.expression())
            # Aggregates ignore empty and text cells in references, including
            # for MIN and MAX where treating them as zero would change results.
            for key in refs:
                item = self.lookup(key, aggregate=True)
                if item is not None:
                    values.append(item)
            if self.parts[self.index] != ",":
                break
            self.take(",")
        self.take(")")
        if name == "SUM" or not values:
            return finite(math.fsum(values))
        return min(values) if name == "MIN" else max(values)


def evaluate(model, output, changes):
    # Memoization is per edit so dependent formulas always see the new value.
    memo = changes.copy()
    active = set()
    remaining = 100_000

    def lookup(key, aggregate=False):
        nonlocal remaining
        remaining -= 1
        require(remaining >= 0 and key not in active, "large or cyclic calculation")
        if key not in memo:
            cell = model.get(key)
            if cell is None or cell is TEXT:
                position(key)
                if aggregate:
                    return None
                require(cell is None and key != output, "expected a numeric cell")
                return 0.0
            if isinstance(cell, str):
                active.add(key)
                parser = Formula(tokens(cell), lookup)
                cell = parser.expression()
                require(not parser.parts[parser.index], "unexpected trailing token")
                active.remove(key)
            memo[key] = cell
        return memo[key]

    return lookup(output)


def check(args):
    inputs = cells(args.inputs, 100)
    out = args.output
    position(out)
    require(out not in inputs, "output overlaps inputs")
    step, tol = finite(args.step), finite(args.tol)
    require(step != 0 and tol >= 0, "invalid step or tolerance")
    test = read_model(args.file, args.sheet)
    ref = read_model(args.reference, args.sheet) if args.reference else None
    for key in inputs:
        require(isinstance(test.get(key), float), "expected a numeric input")
        if ref is not None:
            require(ref.get(key) == test[key], "different starting inputs")
    base = evaluate(test, out, {})
    failures = []
    if ref is not None:
        baseline = evaluate(ref, out, {})
        if abs(base - baseline) > tol:
            failures.append({"input": None})
    else:
        delta = finite(args.expect_change)
        wanted = finite(base + delta)
        require(
            (not delta or wanted != base) and abs((wanted - base) - delta) <= tol,
            "expected change loses precision",
        )

    for key in inputs:
        old = test[key]
        new = finite(old + step)
        require(new != old and abs((new - old) - step) <= tol, "step loses precision")
        change = {key: new}
        actual = evaluate(test, out, change)
        if isinstance(test[out], str) and actual == base:
            require(math.ulp(base) < abs(step), "unresolvable output")
        if ref is not None:
            expected = evaluate(ref, out, change)
            if isinstance(ref[out], str) and expected == baseline:
                require(math.ulp(baseline) < abs(step), "unresolvable reference")
            error = actual - expected
        else:
            error = (actual - base) - delta
        if abs(error) > tol:
            failures.append({"input": key})
    return {
        "status": "fail" if failures else "pass",
        "edits": len(inputs),
        "failures": failures,
    }


class Parser(argparse.ArgumentParser):
    def error(self, message):
        raise ValueError("invalid arguments")


def main():
    parser = Parser(description=__doc__, allow_abbrev=False)
    parser.add_argument("file", type=Path)
    parser.add_argument("--sheet", required=True)
    parser.add_argument("--inputs", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--step", required=True, type=float)
    parser.add_argument("--tol", default=1e-7, type=float)
    rule = parser.add_mutually_exclusive_group(required=True)
    rule.add_argument("--expect-change", type=float)
    rule.add_argument("--reference", type=Path)
    try:
        result = check(parser.parse_args())
    except (
        OSError,
        ValueError,
        KeyError,
        ArithmeticError,
        RuntimeError,
        EOFError,
        BadZipFile,
        ElementTree.ParseError,
        zlib.error,
    ):
        # Exceptions can contain sheet names, paths or cell contents.
        print(
            json.dumps(
                {
                    "status": "inconclusive",
                    "reason": "Cannot verify this workbook or rule.",
                }
            )
        )
        return 2
    print(json.dumps(result))
    return int(bool(result["failures"]))


if __name__ == "__main__":
    sys.exit(main())
