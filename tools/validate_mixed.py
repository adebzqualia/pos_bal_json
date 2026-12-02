"""Independently verify uniform JSON against saved, full reference workbooks.

Usage::

    python tools/validate_mixed.py input/Q2_2026 \
        --reports output/Q2_2026/reports.json \
        --output validation/mixed_reference_validation.json

Only reporting worksheets are iterated: KPI_X, prefixed KPI_X, or Romania's
three alternative reporting sheets. No Base/customer rows are read, calculated,
or copied. Two independent openpyxl views supply original formulas/literals and
the values saved by Excel. No production converter module is imported.

This verifies retention and agreement with SAVED values, not cache freshness or
native Excel recalculation. Base-only files need their full reference workbook
for this comparison. Declared-but-unprovided files are listed, never validated.
Use --config with the same alternate configuration supplied to the converter;
its expected_files entries remain relative to the input directory.
"""
from __future__ import annotations

import argparse
from collections import Counter
from datetime import date, datetime, time, timedelta, timezone
from decimal import Decimal, InvalidOperation
import hashlib
import json
from pathlib import Path, PurePosixPath
import re
import sys
import unicodedata
import warnings

import openpyxl
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries


KPI_SHEET = re.compile(r"(?:.*_)?KPI_\d+", re.IGNORECASE)
ROMANIA_SHEETS = ("Project monitoring", "Planning", "Quantitative follow up")
EXTENSIONS = {".xlsx", ".xlsm"}
SECTIONS = {
    "KPI_1": ("stock_amount", "stock_contract_count"),
    "KPI_2": ("efficiency_by_vintage", "efficiency_by_month"),
    "KPI_3": ("balances_by_amount", "balances_by_positive_balance_date"),
}
ABS_TOLERANCE = Decimal("1e-7")
REL_TOLERANCE = Decimal("1e-12")
UNAVAILABLE = {"unavailable", "undefined", "error"}
PLACEHOLDERS = {"", "-", "–", "—", "n/a", "na", "n.a.", "#n/a"}
NUMERIC_KINDS = {"amount", "count", "ratio", "percentage"}
ADDRESS = re.compile(r"[A-Z]{1,3}[1-9]\d*")
CURRENCY = r"(?:EUR|USD|GBP|CHF|CAD|AUD|JPY|CNY|SEK|NOK|DKK|PLN|[€$£¥])"


def native(value):
    if isinstance(value, Decimal):
        return int(value) if value == value.to_integral_value() else float(value)
    if isinstance(value, (date, datetime, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return value.total_seconds()
    return value


def numeric(value):
    return isinstance(value, (int, float, Decimal)) and not isinstance(value, bool)


def equal(actual, expected):
    """Preserve strings and booleans; use stated tolerances only for numbers."""
    actual, expected = native(actual), native(expected)
    if isinstance(actual, bool) or isinstance(expected, bool):
        return type(actual) is type(expected) and actual == expected
    if numeric(actual) and numeric(expected):
        a, b = Decimal(str(actual)), Decimal(str(expected))
        return a.is_finite() and b.is_finite() and abs(a - b) <= max(
            ABS_TOLERANCE, REL_TOLERANCE * max(abs(a), abs(b)))
    return type(actual) is type(expected) and actual == expected


def parse_numeric_text(value, *, percent=False):
    """Independent, explicit French/international numeric-text normalization.

    One comma/dot is decimal. With both, the last separator is decimal and
    the other must group thousands. Spaces/NBSP/apostrophes group thousands.
    Parentheses, a trailing minus, currency symbols and scientific notation
    are permitted. Percent text is divided by 100 only for a ratio measure.
    Invalid text raises ValueError; it is never converted to zero.
    """
    text = unicodedata.normalize("NFKC", value).strip()
    has_percent = percent and text.endswith("%")
    if has_percent:
        text = text[:-1].strip()
    text = text.replace("−", "-").replace("’", "'")

    def strip_currency(s):
        s = re.sub(r"^" + CURRENCY + r"\s*", "", s, flags=re.I).strip()
        return re.sub(r"\s*" + CURRENCY + r"$", "", s, flags=re.I).strip()

    text = strip_currency(text)
    negative = text.startswith("(") and text.endswith(")")
    if negative:
        text = strip_currency(text[1:-1].strip())
    if text.endswith("-"):
        if negative:
            raise ValueError("Multiple signs")
        negative, text = True, text[:-1].strip()
    if text.startswith(("-", "+")):
        if negative:
            raise ValueError("Multiple signs")
        negative, text = text[0] == "-", strip_currency(text[1:].strip())
    if not text:
        raise ValueError("No numeric content")
    if re.fullmatch(r"\d+(?:[.,]\d+)?[eE][+-]?\d+", text, flags=re.ASCII):
        canonical = text.replace(",", ".")
    else:
        comma, dot = text.count(","), text.count(".")
        separator = None
        if comma and dot:
            separator = "," if text.rfind(",") > text.rfind(".") else "."
            if text.count(separator) != 1:
                raise ValueError("Multiple decimal separators")
        elif comma == 1:
            separator = ","
        elif dot == 1:
            separator = "."
        if separator:
            integer, fraction = text.rsplit(separator, 1)
            if not re.fullmatch(r"[0-9]+", fraction):
                raise ValueError("Invalid fraction")
        else:
            integer, fraction = text, None
        integer = re.sub(r"\s+", " ", integer)
        if re.search(r"[ ,'\.]", integer):
            groups = re.split(r"[ ,'\.]", integer)
            if not (1 <= len(groups[0]) <= 3 and all(len(g) == 3 for g in groups[1:])):
                raise ValueError("Invalid thousands grouping")
            integer = "".join(groups)
        integer = integer or "0"
        if not re.fullmatch(r"[0-9]+", integer):
            raise ValueError("Invalid numeric text")
        canonical = integer + ("." + fraction if fraction is not None else "")
    try:
        result = Decimal(("-" if negative else "") + canonical)
    except InvalidOperation as exc:
        raise ValueError("Invalid decimal") from exc
    if not result.is_finite():
        raise ValueError("Non-finite number")
    return result / 100 if has_percent else result


def read_json(path):
    def invalid_constant(value):
        raise ValueError(f"Non-finite JSON constant {value}")
    with Path(path).open(encoding="utf-8-sig") as handle:
        return json.load(handle, parse_constant=invalid_constant)


def file_hash(path):
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def reference_cells(path):
    """Read only reporting cells, independently of converter inventories."""
    formulas = values = None
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        try:
            formulas = openpyxl.load_workbook(path, read_only=True, data_only=False, keep_links=False)
            values = openpyxl.load_workbook(path, read_only=True, data_only=True, keep_links=False)
            selected = [s for s in formulas.sheetnames if KPI_SHEET.fullmatch(s)]
            if not selected and "Quantitative follow up" in formulas.sheetnames:
                selected = [s for s in ROMANIA_SHEETS if s in formulas.sheetnames]
            if not selected:
                raise ValueError("No original reporting worksheets: saved-value validation requires the full reference workbook")
            sheets = {}
            for name in selected:
                f_sheet, v_sheet = formulas[name], values[name]
                # Ignore unreliable declared dimensions; stream actual XML rows.
                f_sheet.reset_dimensions()
                v_sheet.reset_dimensions()
                cached = {c.coordinate: (c.value, c.data_type)
                          for row in v_sheet.iter_rows() for c in row if c.value is not None}
                cells = {}
                for row in f_sheet.iter_rows():
                    for cell in row:
                        if cell.value is None:
                            continue
                        formula = cell.value if cell.data_type == "f" else None
                        if formula is not None and not isinstance(formula, str):
                            raise ValueError(f"Unsupported array/data-table formula at {name}!{cell.coordinate}")
                        saved, saved_type = cached.get(cell.coordinate, (None, None))
                        cells[cell.coordinate] = {
                            "formula": formula,
                            "literal": native(cell.value) if formula is None else None,
                            "value": native(saved if formula is not None else cell.value),
                            "date_value": isinstance(saved if formula is not None else cell.value, (date, datetime, time)),
                            "error": saved if formula is not None and saved_type == "e" else cell.value if cell.data_type == "e" else None,
                            "number_format": cell.number_format,
                            "cache_missing": formula is not None and saved is None,
                        }
                sheets[name] = cells
            return sheets, sorted({str(w.message) for w in caught})
        finally:
            if formulas is not None:
                formulas.close()
            if values is not None:
                values.close()


def split_address(value):
    if not isinstance(value, str) or "!" not in value:
        raise ValueError("A source address must include its worksheet")
    sheet, address = value.rsplit("!", 1)
    if sheet.startswith("'") and sheet.endswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    address = address.replace("$", "").upper()
    if not sheet or not ADDRESS.fullmatch(address):
        raise ValueError("Invalid single-cell source address")
    return sheet, address


def relative_path(value):
    if not isinstance(value, str):
        raise ValueError("Missing source.relative_path")
    path = PurePosixPath(value.replace("\\", "/"))
    if path.is_absolute() or ".." in path.parts or not path.parts or ":" in path.parts[0]:
        raise ValueError("Source relative path is not inside the input folder")
    return path.as_posix()


def reference_dependencies(reference, manual_roots):
    """Resolve literal A1/range dependencies without reading any record sheet."""
    all_cells = {f"{name}!{address}": cell for name, cells in reference.items() for address, cell in cells.items()}
    candidates = set(all_cells) | set(manual_roots)
    by_sheet = {}
    for key in candidates:
        sheet, address = split_address(key)
        by_sheet.setdefault(sheet, []).append((key, coordinate_to_tuple(address)))
    graph = {}
    for key, cell in all_cells.items():
        if not cell["formula"]:
            continue
        owner = key.rsplit("!", 1)[0]
        edges = set()
        for token in Tokenizer(cell["formula"]).items:
            if token.type != "OPERAND" or token.subtype != "RANGE":
                continue
            token_text = token.value
            if "!" in token_text:
                sheet, address = token_text.rsplit("!", 1)
                if sheet.startswith("'") and sheet.endswith("'"):
                    sheet = sheet[1:-1].replace("''", "'")
            else:
                sheet, address = owner, token_text
            if sheet not in by_sheet:
                continue
            try:
                left, top, right, bottom = range_boundaries(address.replace("$", ""))
            except ValueError:
                continue  # Names/external expressions cannot prove an allowed null.
            for candidate, (row, column) in by_sheet[sheet]:
                if ((left is None or column >= left) and (right is None or column <= right)
                        and (top is None or row >= top) and (bottom is None or row <= bottom)):
                    edges.add(candidate)
        graph[key] = edges
    memo = {}

    def roots(key, trail=frozenset()):
        if key in manual_roots:
            return {key}
        if key in memo:
            return memo[key]
        if key in trail:
            return set()
        found = set()
        for dependency in graph.get(key, ()):
            found.update(roots(dependency, trail | {key}))
        memo[key] = found
        return found
    return roots


class Validator:
    def __init__(self, *, max_differences=100, details=False, config_path=None):
        self.max_differences = max_differences
        self.details = details
        self.config_path = Path(config_path) if config_path is not None else None
        self.differences = []
        self.difference_count = 0

    def difference(self, result, code, location, *, expected=None, actual=None, message=None):
        self.difference_count += 1
        if result is not None:
            result["counters"]["differences"] += 1
        item = {"file": result["relative_input"] if result else None, "code": code, "location": location}
        if expected is not None:
            item["expected"] = native(expected)
        if actual is not None:
            item["actual"] = native(actual)
        if message:
            item["message"] = message
        if len(self.differences) < self.max_differences:
            self.differences.append(item)

    def check(self, condition, result, code, location, **details):
        if not condition:
            self.difference(result, code, location, **details)
        return condition

    def manual_roots(self, reference, report, result):
        """Require explicit missing-input diagnostics and an actual manual slot."""
        declared = set()
        for issue in report.get("quality", {}).get("issues", []):
            if issue.get("code") == "MISSING_MANUAL_INPUT":
                entries = issue.get("cells", issue.get("cell", []))
                declared.update([entries] if isinstance(entries, str) else entries or [])
            elif issue.get("code") == "MISSING_EXPLICIT_INPUTS":
                # The Nordic evaluator uses this diagnostic for both history
                # and FX. Only verified manual cell roots are admitted below.
                declared.update(issue.get("inputs", []))
        supplied = report.get("source", {}).get("manual_inputs_used", {})
        methods = report.get("source", {}).get("sheet_methods", {})
        roots = set()
        for name, sheet in report["source_sheets"].items():
            for address, cell in sheet.get("cells", {}).items():
                if cell.get("reason") not in {"missing_manual_input", "missing_explicit_input"}:
                    continue
                key = f"{name}!{address}"
                if cell.get("reason") == "missing_explicit_input" and (
                        cell.get("source_formula") or cell.get("missing_inputs") != [key]):
                    continue
                original = reference.get(name, {}).get(address, {})
                row = re.search(r"\d+$", address)
                row_number = int(row[0]) if row else -1
                # Both audited templates identify history explicitly in column B.
                history_label = reference.get(name, {}).get(f"B{row_number}", {}).get("value", "")
                history_slot = (name.upper().endswith("KPI_2") and
                                "reminder stock" in str(history_label).casefold() and
                                "m-1" in str(history_label).casefold() and
                                address.startswith(("C", "D", "E", "F")))
                # These isolated hard-coded monthly figures are the other
                # audited manual cells, not arbitrary absent calculated cells.
                monthly_slot = name == "KPI_2" and address in {"G34", "G42"}
                valid = (cell.get("value") is None and cell.get("status") == "unavailable"
                         and cell.get("missing_inputs") == [key] and key in declared
                         and supplied.get(key) is None and not original.get("formula")
                         and not cell.get("source_formula") and (history_slot or monthly_slot)
                         and methods.get(name) == "Base_calculation")
                if self.check(valid, result, "unproven_missing_manual_input", key,
                              message="An allowed manual null needs an explicit diagnostic, an audited manual position, no supplied value, and no original formula."):
                    roots.add(key)
        return roots

    def cell(self, key, original, retained, roots, dependencies, result):
        counts = result["counters"]
        counts["original_nonempty_cells"] += 1
        counts["original_formula_cells" if original["formula"] else "original_literal_cells"] += 1
        before = counts["differences"]
        if not isinstance(retained, dict):
            counts["missing_original_cells"] += 1
            self.difference(result, "original_cell_missing", key)
            return
        counts["retained_original_cells"] += 1
        if self.check(retained.get("number_format") == original["number_format"], result,
                      "number_format_changed", key, expected=original["number_format"], actual=retained.get("number_format")):
            counts["number_format_matches"] += 1
        if original["formula"]:
            if self.check(retained.get("source_formula") == original["formula"], result,
                          "formula_changed", key, expected=original["formula"], actual=retained.get("source_formula")):
                counts["formula_text_matches"] += 1
        else:
            if self.check("source_literal" in retained and not retained.get("source_formula")
                          and equal(retained.get("source_literal"), original["literal"]), result,
                          "source_literal_changed", key, expected=original["literal"], actual=retained.get("source_literal")):
                counts["literal_metadata_matches"] += 1
        actual, expected = retained.get("value"), original["value"]
        status = retained.get("status")
        declared_missing = set(retained.get("missing_inputs", []))
        proved_missing = dependencies(key)
        manual_null = (actual is None and status == "unavailable" and bool(declared_missing)
                       and declared_missing <= roots and declared_missing == proved_missing
                       and retained.get("reason") in {"missing_manual_input", "unavailable_dependency", "missing_explicit_input"})
        if proved_missing and not manual_null:
            self.difference(result, "missing_manual_input_not_propagated", key,
                            expected={"value": None, "missing_inputs": sorted(proved_missing)},
                            actual={"value": actual, "status": status, "missing_inputs": sorted(declared_missing)})
        if original["error"]:
            counts["original_excel_errors"] += 1
        if manual_null:
            kind = "missing_manual_input" if key in roots else "missing_manual_dependency"
            counts["expected_" + kind] += 1
            result["expected_unavailable"].append({"source_address": key, "kind": kind,
                                                   "missing_inputs": sorted(declared_missing),
                                                   "saved_value": expected})
            outcome = "expected_manual_unavailable"
        elif original["error"]:
            valid = actual is None and status in {"error", "undefined"}
            if retained.get("excel_error") is not None:
                valid = valid and retained["excel_error"] == original["error"]
            if self.check(valid, result, "excel_error_not_preserved", key,
                          expected={"value": None, "status": "error or undefined", "excel_error": original["error"]},
                          actual={"value": actual, "status": status, "excel_error": retained.get("excel_error")}):
                counts["expected_source_errors"] += 1
                result["expected_unavailable"].append({"source_address": key, "kind": "source_excel_error",
                                                       "excel_error": original["error"], "status": status})
            outcome = "source_excel_error"
        elif original["cache_missing"]:
            counts["unverifiable_formula_caches"] += 1
            self.difference(result, "original_formula_cache_missing", key,
                            message="No saved result is available for comparison; native Excel recalculation was not performed.")
            outcome = "unverifiable_cache"
        else:
            valid = equal(actual, expected) and status not in UNAVAILABLE
            if self.check(valid, result, "value_changed_or_unexpected_null", key,
                          expected={"value": expected, "available": True}, actual={"value": actual, "status": status}):
                counts["saved_value_matches"] += 1
                category = "numeric" if numeric(expected) else "date" if original["date_value"] else "text_or_other"
                counts["saved_" + category + "_matches"] += 1
            outcome = "saved_value_match" if valid else "different"
        if self.details:
            result["cell_results"].append({"source_address": key, "outcome": outcome,
                                           "metadata_matches": counts["differences"] == before,
                                           "expected": expected, "actual": actual})

    def metric(self, metric, report, reference, result, location):
        counts = result["counters"]
        counts["normalized_metrics_checked"] += 1
        before = counts["differences"]
        if not isinstance(metric, dict):
            self.difference(result, "invalid_normalized_metric", location)
            return
        key = metric.get("source_address")
        try:
            name, address = split_address(key)
        except ValueError as exc:
            self.difference(result, "invalid_metric_source_address", location, actual=key, message=str(exc))
            return
        source_sheet = report["source_sheets"].get(name)
        if not isinstance(source_sheet, dict):
            self.difference(result, "metric_source_sheet_missing", location, actual=key)
            return
        raw = source_sheet.get("cells", {}).get(address)
        if raw is None:
            good = (address not in reference.get(name, {}) and metric.get("value") is None
                    and metric.get("status") == "not_reported"
                    and metric.get("reason") == "blank_or_merged_source_position")
            self.check(good, result, "metric_source_cell_missing", location, actual=key)
            if good:
                counts["blank_not_reported_metric_positions"] += 1
        else:
            value, status = raw.get("value"), raw.get("status")
            kind = metric.get("unit", {}).get("kind")
            expected, expected_status = value, status
            conversion = None
            if kind in NUMERIC_KINDS and status not in UNAVAILABLE:
                if isinstance(value, str):
                    if value.strip().casefold() in PLACEHOLDERS:
                        expected, expected_status, conversion = None, "not_reported", "placeholder"
                    else:
                        try:
                            expected = native(parse_numeric_text(value, percent=kind in {"ratio", "percentage"}))
                            conversion = "numeric_text"
                        except ValueError:
                            expected, expected_status, conversion = None, "not_reported", "nonnumeric_text"
                elif value is None:
                    expected_status = "not_reported"
                elif isinstance(value, bool):
                    expected, expected_status, conversion = None, "error", "boolean_numeric_error"
            self.check(equal(metric.get("value"), expected) and metric.get("status") == expected_status,
                       result, "normalized_metric_mismatch", location,
                       expected={"source_address": key, "value": expected, "status": expected_status},
                       actual={"value": metric.get("value"), "status": metric.get("status")})
            for attribute in ("source_formula", "number_format"):
                self.check(metric.get(attribute) == raw.get(attribute), result,
                           "normalized_metric_metadata_changed", location + "/" + attribute,
                           expected=raw.get(attribute), actual=metric.get(attribute))
            if conversion in {"placeholder", "numeric_text", "nonnumeric_text"}:
                self.check(metric.get("original_text") == value, result, "normalization_original_text_missing", location,
                           expected=value, actual=metric.get("original_text"))
                counts["normalized_" + conversion + "_positions"] += 1
            raw_unit, metric_unit = raw.get("unit", {}), metric.get("unit", {})
            if raw_unit.get("kind") == "amount" and metric_unit.get("kind") == "amount":
                for attribute in ("currency", "scale"):
                    if attribute in raw_unit:
                        self.check(metric_unit.get(attribute) == raw_unit[attribute], result,
                                   "normalized_amount_unit_changed", location + "/unit/" + attribute,
                                   expected=raw_unit[attribute], actual=metric_unit.get(attribute))
            if key == "NOR_KPI_1!B29":
                self.check(raw_unit.get("currency") == "NOK" and metric_unit.get("currency") == "NOK",
                           result, "norway_actual_currency_relabelled", location,
                           expected="NOK", actual=metric_unit.get("currency"))
            if kind in {"ratio", "percentage"} and numeric(expected):
                self.check(equal(metric.get("percentage_value"), Decimal(str(expected)) * 100), result,
                           "percentage_value_mismatch", location,
                           expected=Decimal(str(expected)) * 100, actual=metric.get("percentage_value"))
        if counts["differences"] == before:
            counts["normalized_metrics_matched"] += 1

    def normalized(self, report, reference, result):
        main_missing = []
        groups = [("main", report)] + [(f"additional_reports/{i}", group)
                                       for i, group in enumerate(report.get("additional_reports", []))]
        for group_path, group in groups:
            sections = []
            for kpi_id, required in SECTIONS.items():
                kpi = group.get("kpis", {}).get(kpi_id)
                if not isinstance(kpi, dict):
                    self.difference(result, "canonical_kpi_missing", group_path + "/kpis/" + kpi_id)
                    continue
                existing = kpi.get("sections", {})
                for section_id in required:
                    if section_id not in existing:
                        self.difference(result, "canonical_section_missing", group_path + "/kpis/" + kpi_id + "/" + section_id)
                for section_id, section in existing.items():
                    path = f"{group_path}/kpis/{kpi_id}/sections/{section_id}"
                    sections.append((path, section))
                    if section.get("status") == "not_reported":
                        result["missing_sections"].append({"group": group_path, "entity": group.get("entity"),
                                                           "reporting_date": group.get("reporting_date"),
                                                           "section": kpi_id + "." + section_id,
                                                           "reason": section.get("reason", "all_source_positions_not_reported")})
                        result["counters"]["not_reported_sections"] += 1
                        if group_path == "main":
                            main_missing.append(kpi_id + "." + section_id)
            sections.extend((f"{group_path}/additional_sections/{i}", section)
                            for i, section in enumerate(group.get("additional_sections", [])))
            for path, section in sections:
                for row_number, row in enumerate(section.get("rows", [])):
                    for measure, metric in row.get("values", {}).items():
                        self.metric(metric, report, reference, result, f"{path}/rows/{row_number}/values/{measure}")
        self.check(set(report.get("quality", {}).get("not_reported_sections", [])) == set(main_missing),
                   result, "quality_missing_sections_mismatch", "quality/not_reported_sections",
                   expected=sorted(main_missing), actual=report.get("quality", {}).get("not_reported_sections"))

    def file(self, path, relative, report):
        result = {"relative_input": relative, "entity": report.get("entity"),
                  "mode": report.get("source", {}).get("mode"), "status": "pending",
                  "counters": Counter(), "expected_unavailable": [], "missing_sections": []}
        if self.details:
            result["cell_results"] = []
        counts = result["counters"]
        try:
            reference, read_warnings = reference_cells(path)
            result.update(reporting_sheets=list(reference), source_sha256=file_hash(path),
                          reader_warnings=read_warnings, customer_records_read=0)
            counts["reporting_sheets"] = len(reference)
            self.check(report.get("source", {}).get("sha256") == result["source_sha256"], result,
                       "source_file_hash_mismatch", "source/sha256",
                       expected=result["source_sha256"], actual=report.get("source", {}).get("sha256"))
            if not isinstance(report.get("source_sheets"), dict):
                raise ValueError("Report source_sheets must be an object")
            roots = self.manual_roots(reference, report, result)
            dependencies = reference_dependencies(reference, roots)
            methods = report.get("source", {}).get("sheet_methods", {})
            for name, cells in reference.items():
                retained_sheet = report["source_sheets"].get(name)
                if not isinstance(retained_sheet, dict):
                    self.difference(result, "reporting_sheet_missing", name)
                    retained_sheet = {}
                retained = retained_sheet.get("cells", {})
                for address, original in cells.items():
                    self.cell(f"{name}!{address}", original, retained.get(address), roots, dependencies, result)
                    if methods.get(name) == "reported_cells" and address in retained:
                        expected_method = "reported_formula_cache" if original["formula"] else "reported_literal"
                        self.check(retained[address].get("source_method") == expected_method, result,
                                   "direct_source_method_changed", f"{name}!{address}",
                                   expected=expected_method, actual=retained[address].get("source_method"))
                for address, extra in retained.items():
                    if address in cells:
                        continue
                    key = f"{name}!{address}"
                    counts["added_reporting_cells"] += 1
                    if key in roots:
                        counts["added_missing_manual_placeholders"] += 1
                        counts["expected_missing_manual_input"] += 1
                        result["expected_unavailable"].append({"source_address": key, "kind": "missing_manual_input",
                                                               "original_cell_blank": True, "missing_inputs": [key]})
                    elif extra.get("value") is not None:
                        self.difference(result, "value_added_to_original_blank_cell", key, actual=extra.get("value"))
                    elif extra.get("status") in UNAVAILABLE:
                        self.difference(result, "unproven_added_unavailable_cell", key, actual=extra)
            if "NOR_KPI_1" in reference and "B29" in reference["NOR_KPI_1"]:
                unit = report["source_sheets"].get("NOR_KPI_1", {}).get("cells", {}).get("B29", {}).get("unit", {})
                self.check(unit.get("currency") == "NOK", result, "norway_source_currency_relabelled", "NOR_KPI_1!B29/unit",
                           expected="NOK", actual=unit.get("currency"))
            self.normalized(report, reference, result)
            # A direct sheet in a hybrid workbook must remain a direct source.
            direct = [name for name in reference if methods.get(name) == "reported_cells"]
            result["directly_reported_sheets"] = direct
            result["base_calculated_sheets"] = [name for name in reference if methods.get(name) == "Base_calculation"]
            result["report_quality_status"] = report.get("quality", {}).get("status")
        except Exception as exc:
            counts["validation_errors"] += 1
            self.difference(result, "validation_error", relative, message=f"{type(exc).__name__}: {exc}")
        counts.setdefault("differences", 0)
        counts.setdefault("validation_errors", 0)
        result["status"] = "passed" if counts["differences"] == 0 else "failed"
        result["counters"] = dict(sorted(counts.items()))
        return result

    def run(self, input_directory, reports_path):
        root, reports_path = Path(input_directory).resolve(), Path(reports_path).resolve()
        if not root.is_dir():
            raise ValueError(f"Input folder does not exist: {root}")
        # Match the converter's path semantics: an explicit relative config
        # path is resolved from the working directory, never from input_root.
        config_path = self.config_path.resolve() if self.config_path is not None else root / "config.json"
        if self.config_path is not None and not config_path.is_file():
            raise FileNotFoundError(f"Configuration file does not exist: {config_path}")
        payload = read_json(reports_path)
        if not isinstance(payload, dict) or not isinstance(payload.get("reports"), list):
            raise ValueError("reports.json must contain a reports list")
        if payload.get("schema_version") != "3.0":
            raise ValueError("This validator requires uniform report schema_version 3.0")
        inputs = {}
        for folder in ("base", "non_base"):
            directory = root / folder
            if not directory.is_dir():
                self.difference(None, "input_subfolder_missing", folder)
                continue
            for path in directory.rglob("*"):
                if path.is_file() and path.suffix.casefold() in EXTENSIONS and not path.name.startswith("~$"):
                    inputs[path.relative_to(root).as_posix()] = path
        reports = {}
        for index, report in enumerate(payload["reports"]):
            if not isinstance(report, dict):
                self.difference(None, "invalid_report", f"reports/{index}")
                continue
            try:
                relative = relative_path(report.get("source", {}).get("relative_path"))
            except ValueError as exc:
                self.difference(None, "invalid_report_input_path", f"reports/{index}", message=str(exc))
                continue
            if relative in reports:
                self.difference(None, "duplicate_report", relative)
            reports[relative] = report
        files = []
        for relative, path in sorted(inputs.items()):
            if relative not in reports:
                self.difference(None, "input_file_has_no_report", relative)
                continue
            files.append(self.file(path, relative, reports[relative]))
        for relative in set(reports) - set(inputs):
            self.difference(None, "reported_input_file_not_provided", relative)
        for error in payload.get("errors", []):
            self.difference(None, "converter_reported_error", str(error.get("relative_input", "errors")), actual=error)
        declared_missing = payload.get("expected_but_not_supplied", [])
        if not isinstance(declared_missing, list) or not all(isinstance(p, str) for p in declared_missing):
            raise ValueError("expected_but_not_supplied must be a list of input paths")
        for item in declared_missing:
            if relative_path(item) in inputs:
                self.difference(None, "provided_file_marked_unprovided", item)
        if config_path.is_file():
            config = read_json(config_path)
            expected_missing = sorted(relative_path(p) for p in config.get("expected_files", []) if relative_path(p) not in inputs)
            self.check(sorted(declared_missing) == expected_missing, None, "unprovided_files_list_mismatch", "expected_but_not_supplied",
                       expected=expected_missing, actual=sorted(declared_missing))
        totals = Counter()
        for result in files:
            totals.update(result["counters"])
        totals.update(input_files=len(inputs), report_objects=len(payload["reports"]),
                      files_validated=len(files), files_passed=sum(r["status"] == "passed" for r in files),
                      files_failed=sum(r["status"] == "failed" for r in files),
                      expected_files_not_supplied=len(declared_missing))
        totals["differences"] = self.difference_count
        totals["customer_records_read"] = 0
        return {
            "validation_schema_version": "1.0",
            "created_utc": datetime.now(timezone.utc).isoformat(),
            "status": "passed" if not self.difference_count else "failed",
            "input_folder": str(root), "reports_file": str(reports_path),
            "config_file": str(config_path) if config_path.is_file() else None,
            "reports_sha256": file_hash(reports_path),
            "method": {
                "reader": "Independent openpyxl formula and data_only views; no production reader imports",
                "scope": "Every original nonempty KPI/prefixed-KPI cell, Romania's three alternative sheets, and every normalized metric",
                "comparison": "Retained original formula/literal/format and value versus the source's saved result; normalized metrics versus retained cells",
                "absolute_tolerance": str(ABS_TOLERANCE), "relative_tolerance": str(REL_TOLERANCE),
                "numeric_acceptance": "abs(actual-expected) <= max(abs_tolerance, rel_tolerance * max(abs(actual), abs(expected)))",
                "native_excel_recalculation_performed": False,
                "cache_freshness_verified": False,
                "base_records_read": False,
                "limitations": ["Agreement with saved values does not prove that Excel recalculated those values recently.",
                                "Missing manual inputs and original Excel errors are expected unavailability, not successful numeric matches.",
                                "Absent source sections and unprovided files are listed explicitly; their values are not invented.",
                                "This tool checks retention and normalization; independent Base-only and formula-semantics tests are separate."],
            },
            "totals": dict(sorted(totals.items())), "files": files,
            "unprovided_files": [{"relative_input": p, "status": "not_provided", "validated": False}
                                 for p in sorted(declared_missing)],
            "differences": self.differences,
            "differences_omitted": max(0, self.difference_count - len(self.differences)),
        }


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("input_directory", type=Path, help="Full reference folder containing base and non_base")
    parser.add_argument("--reports", type=Path, required=True, help="Uniform reports.json to verify")
    parser.add_argument("--output", type=Path, required=True, help="Write the validation evidence JSON")
    parser.add_argument("--config", type=Path, help="Same alternate config used by conversion; default: INPUT/config.json")
    parser.add_argument("--max-differences", type=int, default=100, help="Maximum individual difference records to save (all are counted)")
    parser.add_argument("--include-cell-details", action="store_true", help="Include every reporting-cell comparison; never includes Base records")
    args = parser.parse_args(argv)
    if args.max_differences < 1:
        parser.error("--max-differences must be positive")
    if args.output.resolve() == args.reports.resolve() or args.output.suffix.casefold() in EXTENSIONS:
        parser.error("--output must be a separate JSON file, not the reports or a source workbook")
    try:
        result = Validator(max_differences=args.max_differences, details=args.include_cell_details,
                           config_path=args.config).run(
            args.input_directory, args.reports)
    except Exception as exc:
        result = {"validation_schema_version": "1.0", "status": "failed", "totals": {"validation_errors": 1},
                  "error": f"{type(exc).__name__}: {exc}", "native_excel_recalculation_performed": False}
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(result, ensure_ascii=False, indent=2, allow_nan=False) + "\n", encoding="utf-8")
    print(json.dumps({"status": result["status"], "output": str(args.output.resolve()),
                      "totals": result.get("totals", {}), **({"error": result["error"]} if "error" in result else {})},
                     ensure_ascii=False, allow_nan=False))
    return 0 if result["status"] == "passed" else 1


if __name__ == "__main__":
    sys.exit(main())
