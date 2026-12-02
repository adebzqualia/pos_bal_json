"""Independently recalculate the formula subset used by the reference workbook.

This DEVELOPMENT tool reads the reference KPI/support sheets. The production
converter does not import it. It is deliberately not a general Excel engine.
Supported functions: SUM, SUMIFS, COUNTIF, COUNTIFS, EDATE, EOMONTH; references,
literal text, concatenation, parentheses and arithmetic. Unsupported syntax
fails visibly. Formula text is parsed, never passed to Python eval().

Blank numeric-criteria cells and Excel errors are excluded from the numeric
inequalities in this reference; empty status criteria match both blank cells
and zero-length strings. Completely empty rows do not match any of this
reference's conditional counts. Text-numeric/date normalization belongs to
the production reader and is separately tested, not imposed on Excel cells.
"""
from __future__ import annotations

import argparse
import calendar
from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
import hashlib
import json
from pathlib import Path
import re
import warnings

import openpyxl
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils.cell import column_index_from_string, range_boundaries
from openpyxl.utils.datetime import from_excel, to_excel

ZERO = Decimal(0)
EXPECTED_RUNTIME_UNAVAILABLE = {
    ("KPI_2", address) for address in
    ("C20", "D20", "E20", "C21", "D21", "E21", "G34", "B34", "G30", "B30",
     "G36", "G38", "B38", "G40", "B40")
}


@dataclass(frozen=True)
class ExcelError:
    code: str


@dataclass(frozen=True)
class RangeRef:
    sheet: str
    address: str


def json_value(value):
    if isinstance(value, Decimal):
        return int(value) if value == value.to_integral_value() else float(value)
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    if isinstance(value, ExcelError):
        return value.code
    return value


def numeric(value):
    if isinstance(value, ExcelError):
        return value
    if value is None or value == "":
        return ZERO
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    return ExcelError("#VALUE!")


def text_value(value):
    if value is None:
        return ""
    if isinstance(value, ExcelError):
        return value
    if isinstance(value, Decimal):
        return format(value, "f").rstrip("0").rstrip(".") if value % 1 else str(int(value))
    return str(value)


class FormulaParser:
    """Pratt parser over openpyxl's tokenizer; no expression execution."""
    PRECEDENCE = {"&": 1, "+": 2, "-": 2, "*": 3, "/": 3}

    def __init__(self, formula, oracle, sheet):
        self.tokens = [t for t in Tokenizer(formula).items if t.type != "WHITE-SPACE"]
        self.position, self.oracle, self.sheet = 0, oracle, sheet

    def peek(self):
        return self.tokens[self.position] if self.position < len(self.tokens) else None

    def take(self):
        token = self.peek()
        if token is None:
            raise ValueError("Unexpected end of formula")
        self.position += 1
        return token

    def parse(self):
        value = self.expression()
        if self.peek() is not None:
            raise ValueError(f"Unsupported remaining token {self.peek().value!r}")
        return value

    def expression(self, minimum=0):
        token = self.take()
        if token.type == "OPERATOR-PREFIX" and token.value in {"+", "-"}:
            value = numeric(self.expression(4))
            if not isinstance(value, ExcelError) and token.value == "-":
                value = -value
        elif token.type == "PAREN" and token.subtype == "OPEN":
            value = self.expression()
            close = self.take()
            if close.type != "PAREN" or close.subtype != "CLOSE":
                raise ValueError("Unbalanced parentheses")
        elif token.type == "FUNC" and token.subtype == "OPEN":
            name = token.value[:-1].upper()
            arguments = []
            if not (self.peek() and self.peek().type == "FUNC" and self.peek().subtype == "CLOSE"):
                while True:
                    arguments.append(self.expression())
                    if self.peek() and self.peek().type == "SEP":
                        self.take()
                        continue
                    break
            close = self.take()
            if close.type != "FUNC" or close.subtype != "CLOSE":
                raise ValueError(f"Unclosed function {name}")
            value = self.oracle.function(name, arguments)
        elif token.type == "OPERAND":
            if token.subtype == "TEXT":
                value = token.value[1:-1].replace('""', '"')
            elif token.subtype == "NUMBER":
                value = Decimal(token.value)
            elif token.subtype == "ERROR":
                value = ExcelError(token.value)
            elif token.subtype == "RANGE":
                value = self.oracle.reference(token.value, self.sheet)
            else:
                raise ValueError(f"Unsupported operand subtype: {token.subtype}")
        else:
            raise ValueError(f"Unsupported token {token.type}: {token.value}")
        while self.peek() and self.peek().type == "OPERATOR-INFIX":
            op = self.peek().value
            precedence = self.PRECEDENCE.get(op)
            if precedence is None:
                raise ValueError(f"Unsupported operator: {op}")
            if precedence < minimum:
                break
            self.take()
            right = self.expression(precedence + 1)
            value = self.binary(op, value, right)
        return value

    @staticmethod
    def binary(op, left, right):
        for value in (left, right):
            if isinstance(value, ExcelError):
                return value
        if op == "&":
            return text_value(left) + text_value(right)
        left, right = numeric(left), numeric(right)
        if isinstance(left, ExcelError):
            return left
        if isinstance(right, ExcelError):
            return right
        if op == "+":
            return left + right
        if op == "-":
            return left - right
        if op == "*":
            return left * right
        if op == "/":
            return left / right if right != 0 else ExcelError("#DIV/0!")
        raise ValueError(op)


class ReferenceOracle:
    def __init__(self, path):
        self.path = Path(path)
        self.values, self.cached, self.formats = {}, {}, {}
        self.formula_cells = set()
        self.memo, self.stack, self._ranges = {}, set(), {}
        self.base_rows = []
        with warnings.catch_warnings():
            warnings.filterwarnings("ignore", message="Print area cannot be set.*")
            workbook = openpyxl.load_workbook(self.path, read_only=True, data_only=False)
            cached = openpyxl.load_workbook(self.path, read_only=True, data_only=True)
        try:
            self.epoch = workbook.epoch
            self.sheet_names = workbook.sheetnames
            self.names = {name: item.attr_text for name, item in workbook.defined_names.items()}
            for sheet in workbook:
                if sheet.title == "Base":
                    for row in sheet.iter_rows(min_col=1, max_col=5):
                        if not any(c.value is not None for c in row):
                            continue
                        # No identifiers or comments are retained by the oracle.
                        self.base_rows.append((None, self._convert(row[1]), self._convert(row[2]),
                                               None, self._convert(row[4])))
                    continue
                self.values[sheet.title], self.cached[sheet.title], self.formats[sheet.title] = {}, {}, {}
                for row in sheet:
                    for cell in row:
                        if cell.value is not None:
                            self.values[sheet.title][cell.coordinate] = self._convert(cell)
                            self.formats[sheet.title][cell.coordinate] = cell.number_format
                            if cell.data_type == "f":
                                self.formula_cells.add((sheet.title, cell.coordinate))
                for row in cached[sheet.title]:
                    for cell in row:
                        if cell.value is not None:
                            self.cached[sheet.title][cell.coordinate] = cell.value
        finally:
            workbook.close()
            cached.close()

    def _convert(self, cell):
        value = cell.value
        if cell.data_type == "e":
            return ExcelError(value)
        if isinstance(value, (date, datetime)):
            return Decimal(str(to_excel(value, self.epoch)))
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return Decimal(str(value))
        return value

    def cell(self, sheet, address):
        address = address.replace("$", "")
        key = sheet, address
        if key in self.memo:
            return self.memo[key]
        if key in self.stack:
            raise ValueError(f"Circular reference: {sheet}!{address}")
        self.stack.add(key)
        try:
            value = self.values[sheet].get(address)
            if key in self.formula_cells:
                value = FormulaParser(value, self, sheet).parse()
            self.memo[key] = value
            return value
        finally:
            self.stack.remove(key)

    def reference(self, address, current_sheet):
        if "!" in address:
            sheet, address = address.rsplit("!", 1)
            sheet = sheet.strip("'").replace("''", "'")
        else:
            sheet = current_sheet
        address = address.replace("$", "")
        if ":" in address:
            return RangeRef(sheet, address)
        if sheet == "Base":
            raise ValueError("This reference has no individual Base cell references; unsupported change.")
        return self.cell(sheet, address)

    def range_values(self, ref):
        if not isinstance(ref, RangeRef):
            return [ref]
        if ref in self._ranges:
            return self._ranges[ref]
        if ref.sheet == "Base":
            match = re.fullmatch(r"([A-Z]+):\1", ref.address)
            if not match:
                raise ValueError(f"Unsupported Base range {ref.address}")
            col = column_index_from_string(match.group(1)) - 1
            values = [row[col] for row in self.base_rows]
        else:
            c1, r1, c2, r2 = range_boundaries(ref.address)
            if r1 is None or r2 is None:
                raise ValueError("Whole-column references only supported for Base")
            from openpyxl.utils.cell import get_column_letter
            values = [self.cell(ref.sheet, f"{get_column_letter(c)}{r}")
                      for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        self._ranges[ref] = values
        return values

    def criterion(self, criterion):
        if isinstance(criterion, ExcelError):
            raise ValueError(f"Error criterion {criterion.code}")
        match = re.fullmatch(r"(<=|>=|<>|<|>|=)?(.*)", str(criterion), re.S)
        op, raw = match.group(1) or "=", match.group(2)
        expected = None
        try:
            expected = Decimal(raw)
        except InvalidOperation:
            if re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", raw):
                expected = Decimal(str(to_excel(datetime.strptime(raw, "%d/%m/%Y"), self.epoch)))
        if expected is not None:
            def matches(value):
                if not isinstance(value, Decimal):
                    return False
                return {"<": value < expected, "<=": value <= expected,
                        ">": value > expected, ">=": value >= expected,
                        "=": value == expected, "<>": value != expected}[op]
            return matches
        if op not in {"=", "<>"}:
            raise ValueError(f"Unsupported nonnumeric criterion {criterion!r}")
        def matches(value):
            if isinstance(value, ExcelError):
                return False
            equal = (value is None or value == "") if raw == "" else (
                isinstance(value, str) and value.casefold() == raw.casefold())
            return equal if op == "=" else not equal
        return matches

    def function(self, name, arguments):
        if name == "SUM":
            total = ZERO
            for arg in arguments:
                for value in self.range_values(arg):
                    if isinstance(value, ExcelError):
                        return value
                    if isinstance(value, Decimal):
                        total += value
            return total
        if name in {"SUMIFS", "COUNTIFS", "COUNTIF"}:
            sum_values = self.range_values(arguments[0]) if name == "SUMIFS" else None
            pairs = arguments[1:] if name == "SUMIFS" else arguments
            if len(pairs) % 2:
                raise ValueError(f"Odd range/criterion arguments in {name}")
            ranges = [self.range_values(pairs[i]) for i in range(0, len(pairs), 2)]
            predicates = [self.criterion(pairs[i + 1]) for i in range(0, len(pairs), 2)]
            if not ranges or len({len(r) for r in ranges}) != 1:
                raise ValueError("Unequal conditional range lengths")
            total = ZERO
            for index, values in enumerate(zip(*ranges)):
                if all(predicate(value) for predicate, value in zip(predicates, values)):
                    if sum_values is None:
                        total += 1
                    else:
                        value = sum_values[index]
                        if isinstance(value, ExcelError):
                            return value
                        if isinstance(value, Decimal):
                            total += value
            return total
        if name in {"EDATE", "EOMONTH"}:
            if len(arguments) != 2:
                raise ValueError(f"{name} expects two arguments")
            original = from_excel(float(numeric(arguments[0])), self.epoch)
            offset = int(numeric(arguments[1]))
            month_index = original.year * 12 + original.month - 1 + offset
            year, month = month_index // 12, month_index % 12 + 1
            end = calendar.monthrange(year, month)[1]
            day = end if name == "EOMONTH" else min(original.day, end)
            result = datetime(year, month, day)
            return Decimal(str(to_excel(result, self.epoch)))
        raise ValueError(f"Unsupported function {name}")

    def display_value(self, sheet, address, value):
        cached = self.cached[sheet].get(address)
        if isinstance(cached, (date, datetime)) and isinstance(value, Decimal):
            return from_excel(float(value), self.epoch).isoformat()
        return json_value(value)


def equivalent(left, right, *, absolute=Decimal("0.0000001"), relative=Decimal("0.000000000001")):
    if isinstance(left, (date, datetime)):
        left = left.isoformat()
    if isinstance(right, (date, datetime)):
        right = right.isoformat()
    if isinstance(left, (int, float, Decimal)) and isinstance(right, (int, float, Decimal)):
        a, b = Decimal(str(left)), Decimal(str(right))
        return abs(a - b) <= max(absolute, relative * max(abs(a), abs(b)))
    # Date-only and midnight ISO datetimes are equivalent report encodings.
    if isinstance(left, str) and isinstance(right, str):
        return left.removesuffix("T00:00:00") == right.removesuffix("T00:00:00")
    return left == right


def validate_reference(path, runtime_report=None):
    oracle = ReferenceOracle(path)
    cells, constants = [], []
    counts = Counter()
    constant_counts = Counter()
    per_sheet = {}
    for sheet, contents in oracle.values.items():
        sheet_counts = Counter()
        for address, formula in contents.items():
            if (sheet, address) not in oracle.formula_cells:
                constant = {"sheet": sheet, "cell": address,
                            "reference_value": oracle.display_value(sheet, address, formula)}
                if runtime_report and sheet.startswith("KPI_"):
                    runtime_cell = runtime_report.get("kpis", {}).get(sheet, {}).get("cells", {}).get(address)
                    if runtime_cell is None:
                        result = "missing_cell"
                    elif runtime_cell.get("value") is None:
                        result = "expected_unavailable" if (sheet, address) in EXPECTED_RUNTIME_UNAVAILABLE else "unexpected_unavailable"
                    else:
                        result = "match" if equivalent(constant["reference_value"], runtime_cell["value"]) else "difference"
                        constant["runtime_value"] = runtime_cell["value"]
                    constant["runtime_comparison"] = result
                    constant_counts[result] += 1
                constants.append(constant)
                continue
            cached = oracle.cached[sheet].get(address)
            row = {"sheet": sheet, "cell": address, "source_formula": formula,
                   "cached": json_value(cached)}
            try:
                value = oracle.cell(sheet, address)
                recalculated = oracle.display_value(sheet, address, value)
                row["recomputed"] = recalculated
                if isinstance(value, Decimal):
                    row["recomputed_exact_decimal"] = str(value)
                row["cached_comparison"] = "match" if equivalent(cached, recalculated) else "difference"
                if isinstance(cached, (float, int)) and isinstance(value, Decimal):
                    row["difference_from_cached"] = json_value(value - Decimal(str(cached)))
                counts[row["cached_comparison"]] += 1
                sheet_counts[row["cached_comparison"]] += 1
            except Exception as exc:
                row["cached_comparison"] = "evaluation_error"
                row["error"] = str(exc)
                counts["evaluation_error"] += 1
                sheet_counts["evaluation_error"] += 1
            if runtime_report and sheet.startswith("KPI_"):
                runtime_cell = runtime_report.get("kpis", {}).get(sheet, {}).get("cells", {}).get(address)
                if runtime_cell is None:
                    row["runtime_comparison"] = "missing_cell"
                elif runtime_cell.get("value") is None:
                    row["runtime_comparison"] = "expected_unavailable" if (sheet, address) in EXPECTED_RUNTIME_UNAVAILABLE else "unexpected_unavailable"
                    row["runtime_status"] = runtime_cell.get("status")
                else:
                    runtime_value = runtime_cell["value"]
                    row["runtime_value"] = runtime_value
                    row["runtime_comparison"] = "match" if equivalent(row.get("recomputed"), runtime_value) else "difference"
                counts["runtime_" + row["runtime_comparison"]] += 1
            cells.append(row)
        per_sheet[sheet] = dict(sheet_counts)
    formula_count = len(cells)
    report = {
        "reference_file": Path(path).name,
        "reference_sha256": hashlib.sha256(Path(path).read_bytes()).hexdigest(),
        "method": "Independent safe parser evaluates the actual reference formulas over retained Base values. No production calculation rules are imported.",
        "scope": "Every formula cell in every KPI sheet and Date calculation; cached results are comparisons only, never formula inputs.",
        "native_excel_recalculation": False,
        "limitations": [
            "This is a validated subset evaluator for this workbook, not a general Excel engine.",
            "Cached equality on the retained rows cannot recover deleted records or prove completeness of the full original dataset.",
            "Absent historical KPI_2 C20:E20 references evaluate as zero in Excel; the production program deliberately marks them unavailable unless supplied.",
            "KPI_2 G34 is a manual zero. Its source value is used only by this reference oracle; the runtime requires an explicit manual input.",
        ],
        "tolerance": {"absolute": "0.0000001", "relative": "0.000000000001"},
        "formula_cells": formula_count, "summary": dict(counts), "per_sheet": per_sheet,
        "constant_cells": len(constants), "runtime_constants_summary": dict(constant_counts),
        "manual_or_historical_inputs": [
            {"cell": "KPI_2!C20", "reference_value": None},
            {"cell": "KPI_2!D20", "reference_value": None},
            {"cell": "KPI_2!E20", "reference_value": None},
            {"cell": "KPI_2!G34", "reference_value": 0},
        ],
        "cells": cells,
        "constants": constants,
    }
    return report


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("reference", type=Path)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--runtime-json", type=Path)
    parser.add_argument("--base-only-output", type=Path)
    args = parser.parse_args(argv)
    runtime = json.loads(args.runtime_json.read_text(encoding="utf-8")) if args.runtime_json else None
    report = validate_reference(args.reference, runtime)
    if args.base_only_output:
        from xlsx_subset import extract_single_sheet
        report["base_only_extraction"] = extract_single_sheet(args.reference, args.base_only_output)
        check = openpyxl.load_workbook(args.base_only_output, read_only=True)
        try:
            report["base_only_extraction"]["verified_sheet_names"] = check.sheetnames
            assert check.sheetnames == ["Base"]
            assert not check.defined_names
        finally:
            check.close()
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(report, indent=2, ensure_ascii=False, allow_nan=False) + "\n", encoding="utf-8")
    print(json.dumps({"output": str(args.output), "formula_cells": report["formula_cells"],
                      "summary": report["summary"], "per_sheet": report["per_sheet"]}, indent=2))
    failures = ("evaluation_error", "runtime_difference", "runtime_missing_cell", "runtime_unexpected_unavailable")
    constant_failures = ("difference", "missing_cell", "unexpected_unavailable")
    return 1 if (any(report["summary"].get(k) for k in failures) or
                 any(report["runtime_constants_summary"].get(k) for k in constant_failures)) else 0


if __name__ == "__main__":
    raise SystemExit(main())
