"""Sparse, read-only XLSX inventory and KPI dependency classification.

This module never opens the Base worksheet XML. Formula values are the values
saved in the workbook, not recalculations. Metadata and support worksheets are
read to trace dependencies and preserve the original reported presentation.
"""
from __future__ import annotations

from collections import defaultdict
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation
import hashlib
import json
from pathlib import Path, PurePosixPath
import posixpath
import re
from typing import Any
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZipFile

from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format, is_timedelta_format
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel


MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
DOCREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"s": MAIN}
KPI_SHEET = re.compile(r"(?:^|_)KPI_\d+$", re.I)
DYNAMIC_FUNCTIONS = {"INDIRECT", "OFFSET", "EVALUATE", "GET.CELL"}


class WorkbookReadError(ValueError):
    """The workbook cannot be read faithfully as an XLSX package."""


def _serial(value: Any) -> Any:
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return value.total_seconds()
    return value


def _text(element: ET.Element | None) -> str:
    if element is None:
        return ""
    # Ignore phonetic guides: only displayed text and rich-text runs count.
    return "".join(node.text or "" for node in element
                   if node.tag == f"{{{MAIN}}}t") + "".join(
        node.text or "" for run in element if run.tag == f"{{{MAIN}}}r"
        for node in run if node.tag == f"{{{MAIN}}}t")


def _target(owner: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(owner), target))


def _relationships(archive: ZipFile, owner: str) -> dict[str, dict[str, str]]:
    path = str(PurePosixPath(owner).parent / "_rels" / (PurePosixPath(owner).name + ".rels"))
    if path not in archive.namelist():
        return {}
    root = ET.fromstring(archive.read(path))
    return {node.attrib["Id"]: {**node.attrib,
            "resolved_target": _target(owner, node.attrib.get("Target", ""))}
            for node in root if node.tag == f"{{{REL}}}Relationship"}


def _styles(archive: ZipFile) -> list[str]:
    if "xl/styles.xml" not in archive.namelist():
        return ["General"]
    tree = ET.fromstring(archive.read("xl/styles.xml"))
    formats = {int(node.attrib["numFmtId"]): node.attrib["formatCode"]
               for node in tree.findall("s:numFmts/s:numFmt", NS)}
    return [formats.get(int(node.attrib.get("numFmtId", 0)),
                        BUILTIN_FORMATS.get(int(node.attrib.get("numFmtId", 0)), "General"))
            for node in tree.findall("s:cellXfs/s:xf", NS)] or ["General"]


def _shared_strings(archive: ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []
    values = []
    with archive.open("xl/sharedStrings.xml") as handle:
        for _, element in ET.iterparse(handle, events=("end",)):
            if element.tag == f"{{{MAIN}}}si":
                values.append(_text(element))
                element.clear()
    return values


def _decode(element: ET.Element, strings: list[str], number_format: str,
            epoch: datetime, *, formula: bool) -> tuple[Any, str, bool, str | None]:
    kind = element.attrib.get("t", "n")
    value_node = element.find("s:v", NS)
    inline = element.find("s:is", NS)
    raw = value_node.text if value_node is not None else None
    present = value_node is not None and (raw is not None or kind == "str")
    if kind == "inlineStr":
        return _text(inline), "s", inline is not None, None
    if not present:
        return None, kind, False, None
    if kind == "s":
        try:
            return strings[int(raw)], "s", True, None
        except (ValueError, IndexError, TypeError) as exc:
            raise WorkbookReadError("Invalid shared-string index") from exc
    if kind == "str":
        return raw or "", "s", True, None
    if kind == "e":
        return None, "e", True, raw or "#ERROR!"
    if kind == "b":
        return raw == "1", "b", True, None
    if kind == "d":
        try:
            value = datetime.fromisoformat((raw or "").replace("Z", "+00:00"))
        except ValueError as exc:
            raise WorkbookReadError(f"Invalid ISO date cell: {raw!r}") from exc
        return _serial(value), "d", True, None
    try:
        number = Decimal(raw or "")
        if not number.is_finite():
            raise InvalidOperation
        if is_date_format(number_format):
            value = from_excel(float(number), epoch,
                               timedelta=is_timedelta_format(number_format))
            return _serial(value), "d", True, None
        value = int(number) if number == number.to_integral_value() else float(number)
        return value, "n", True, None
    except (InvalidOperation, ValueError, OverflowError) as exc:
        raise WorkbookReadError(f"Invalid numeric cell: {raw!r}") from exc


def _comments(archive: ZipFile, worksheet_path: str) -> dict[str, dict[str, Any]]:
    comments = {}
    for relation in _relationships(archive, worksheet_path).values():
        if not relation.get("Type", "").endswith("/comments"):
            continue
        if relation.get("TargetMode") == "External":
            continue
        target = relation["resolved_target"]
        if target not in archive.namelist():
            continue
        tree = ET.fromstring(archive.read(target))
        authors = [node.text or "" for node in tree.findall("s:authors/s:author", NS)]
        for node in tree.findall("s:commentList/s:comment", NS):
            author = int(node.attrib.get("authorId", 0))
            comments[node.attrib["ref"]] = {
                "text": _text(node.find("s:text", NS)),
                "author": authors[author] if 0 <= author < len(authors) else None,
            }
    return comments


def _read_sheet(archive: ZipFile, name: str, path: str, state: str,
                strings: list[str], formats: list[str], epoch: datetime) -> dict:
    cells: dict[str, dict] = {}
    merges = []
    shared = {}
    pending = []
    bounds = [0, 0]
    declared = None
    with archive.open(path) as handle:
        for _, element in ET.iterparse(handle, events=("end",)):
            if element.tag == f"{{{MAIN}}}dimension":
                declared = element.attrib.get("ref")
            elif element.tag == f"{{{MAIN}}}mergeCell":
                merges.append(element.attrib["ref"])
            elif element.tag == f"{{{MAIN}}}c":
                address = element.attrib.get("r")
                if not address:
                    raise WorkbookReadError(f"Cell without an address in {name}")
                formula = element.find("s:f", NS)
                style_id = int(element.attrib.get("s", 0))
                number_format = formats[style_id] if style_id < len(formats) else "General"
                value, value_type, present, error = _decode(
                    element, strings, number_format, epoch, formula=formula is not None)
                if formula is None and not present:
                    element.clear()
                    continue
                cell = {
                    "value": value, "status": "reported", "number_format": number_format,
                    "data_type": "f" if formula is not None else value_type,
                    "value_type": value_type, "excel_data_type": element.attrib.get("t", "n"),
                }
                if formula is not None:
                    text = formula.text or ""
                    cell["source_formula"] = "=" + text if text else None
                    cell["cache_present"] = present
                    if formula.attrib:
                        cell["formula_attributes"] = dict(formula.attrib)
                    if formula.attrib.get("t") == "shared":
                        index = formula.attrib.get("si", "")
                        if text:
                            shared[index] = (address, "=" + text)
                        else:
                            pending.append((address, index))
                    if not present:
                        cell.update(status="unavailable", reason="missing_formula_cache", value=None)
                else:
                    cell["source_literal"] = error if error is not None else value
                if error is not None:
                    cell.update(status="error", reason="excel_error", excel_error=error, value=None)
                if value_type == "n" and value is not None:
                    raw = element.findtext("s:v", namespaces=NS)
                    cell["exact_decimal"] = raw
                row, column = coordinate_to_tuple(address)
                bounds = [max(bounds[0], row), max(bounds[1], column)]
                cells[address] = cell
                element.clear()
            elif element.tag == f"{{{MAIN}}}row":
                element.clear()
    for address, index in pending:
        if index in shared:
            origin, formula = shared[index]
            cells[address]["source_formula"] = Translator(formula, origin=origin).translate_formula(address)
        else:
            cells[address]["formula_resolution_error"] = "missing_shared_formula_master"
    comments = _comments(archive, path)
    for address, comment in comments.items():
        if address in cells:
            cells[address]["comment"] = comment
    return {"sheet_name": name, "cells": cells, "merged_ranges": merges,
            "bounds": bounds, "declared_range": declared, "state": state,
            "comments": comments}


def _dependencies(sheets: dict, all_names: list[str], name_records: list[dict]) -> tuple[dict, list, dict]:
    """Trace static references through support cells and scoped defined names."""
    lookup = {name.casefold(): name for name in all_names}
    names = defaultdict(dict)
    for record in name_records:
        names[record.get("scope")][record["name"].casefold()] = record["value"]
    nodes = {f"{sheet}!{address}": cell for sheet, data in sheets.items()
             for address, cell in data["cells"].items()}
    edges = {}
    unresolved = []
    used_names = set()

    def problem(owner, reason, reference):
        item = {"cell": owner, "reason": reason, "reference": reference}
        if item not in unresolved:
            unresolved.append(item)

    def references(expression, sheet, owner, name_stack=()):
        result = []
        if expression is None:
            problem(owner, "missing_formula_text", None)
            return result
        try:
            tokens = Tokenizer(expression if expression.startswith("=") else "=" + expression).items
        except Exception as exc:
            problem(owner, "unparseable_formula_dependencies", str(exc))
            return result
        for token in tokens:
            if token.type == "FUNC" and token.subtype == "OPEN":
                function = token.value[:-1].upper().removeprefix("_XLFN.")
                if function in DYNAMIC_FUNCTIONS:
                    problem(owner, "dynamic_reference", function)
            if token.type == "OPERAND" and token.subtype == "ERROR":
                if token.value == "#REF!":
                    problem(owner, "broken_reference", token.value)
            if token.type != "OPERAND" or token.subtype != "RANGE":
                continue
            reference = token.value
            if "[" in reference or "]" in reference:
                problem(owner, "external_or_structured_reference", reference)
                continue
            if "!" in reference:
                raw_sheet, address = reference.rsplit("!", 1)
                raw_sheet = raw_sheet.strip("'").replace("''", "'")
            else:
                raw_sheet, address = sheet, reference
            scope_sheet = lookup.get(raw_sheet.casefold(), raw_sheet)
            defined = names.get(scope_sheet, {}).get(address.casefold())
            if defined is None:
                defined = names.get(None, {}).get(address.casefold())
            if defined is not None:
                name_key = (scope_sheet, address.casefold())
                used_names.add(f"{scope_sheet}!{address}")
                if name_key in name_stack:
                    problem(owner, "cyclic_defined_name", reference)
                else:
                    result.extend(references(defined, scope_sheet, owner, name_stack + (name_key,)))
                continue
            if ":" in raw_sheet:
                first, last = raw_sheet.split(":", 1)
                first = lookup.get(first.casefold(), first)
                last = lookup.get(last.casefold(), last)
                if first not in all_names or last not in all_names:
                    problem(owner, "unresolved_3d_reference", reference)
                    continue
                a, b = all_names.index(first), all_names.index(last)
                target_sheets = all_names[min(a, b):max(a, b) + 1]
            else:
                target_sheets = [scope_sheet]
            for target_sheet in target_sheets:
                if target_sheet not in all_names:
                    problem(owner, "missing_worksheet_or_name", reference)
                    continue
                address = address.replace("$", "").upper()
                if not re.fullmatch(r"(?:[A-Z]{1,3}[1-9]\d*(?::[A-Z]{1,3}[1-9]\d*)?|[A-Z]{1,3}:[A-Z]{1,3}|[1-9]\d*:[1-9]\d*)", address):
                    problem(owner, "unresolved_name_or_reference", reference)
                    continue
                try:
                    min_col, min_row, max_col, max_row = range_boundaries(address)
                except ValueError:
                    problem(owner, "unresolved_name_or_reference", reference)
                    continue
                if any(value is not None and value > 16384 for value in (min_col, max_col)) or any(value is not None and value > 1048576 for value in (min_row, max_row)):
                    problem(owner, "out_of_bounds_reference", reference)
                    continue
                if target_sheet.casefold() == "base":
                    result.append(f"{target_sheet}!{address}")
                    continue
                if ":" not in address:
                    result.append(f"{target_sheet}!{address}")
                    continue
                min_col, max_col = min_col or 1, max_col or 16384
                min_row, max_row = min_row or 1, max_row or 1048576
                for candidate in sheets.get(target_sheet, {}).get("cells", {}):
                    row, col = coordinate_to_tuple(candidate)
                    if min_col <= col <= max_col and min_row <= row <= max_row:
                        result.append(f"{target_sheet}!{candidate}")
        return list(dict.fromkeys(result))

    for key, cell in nodes.items():
        if cell.get("data_type") == "f":
            edges[key] = references(cell.get("source_formula"), key.rsplit("!", 1)[0], key)
    cache = {}

    def base_dependency(key, active=()):
        if key.rsplit("!", 1)[0].casefold() == "base":
            return True
        if key in cache:
            return cache[key]
        if key in active:
            problem(key, "circular_reference", key)
            return False
        answer = any(base_dependency(reference, active + (key,)) for reference in edges.get(key, []))
        cache[key] = answer
        return answer

    per_sheet = {}
    for sheet, data in sheets.items():
        if not KPI_SHEET.search(sheet):
            continue
        all_base, numeric_base = [], []
        for address, cell in data["cells"].items():
            if base_dependency(f"{sheet}!{address}"):
                all_base.append(address)
                # Date/country/text headings alone do not make a KPI Base-driven.
                if cell.get("value_type") in {"n", "e", "b"} or cell.get("status") in {"error", "unavailable"}:
                    numeric_base.append(address)
        per_sheet[sheet] = {
            "depends_on_base": bool(numeric_base),
            "mode": "base" if numeric_base else "kpi",
            "base_dependent_metric_cells": numeric_base,
            "all_base_dependent_formula_cells": all_base,
            "formula_count": sum(cell.get("data_type") == "f" for cell in data["cells"].values()),
            "reported_cell_count": len(data["cells"]),
        }
    return per_sheet, unresolved, {"formula_edges": edges, "used_defined_names": sorted(used_names)}


def read_workbook(path: str | Path, *, include_support: bool = True) -> dict:
    """Return a JSON-serializable snapshot without reading any Base rows.

    All standard and country-prefixed KPI sheets are retained. For alternate
    workbooks without KPI sheets, all non-Base sheets are retained. The source
    file is never edited. A formula cache is reported exactly as stored, with
    freshness explicitly unknown; missing and error caches remain unavailable.
    """
    path = Path(path)
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    try:
        with ZipFile(path) as archive:
            workbook_path = "xl/workbook.xml"
            tree = ET.fromstring(archive.read(workbook_path))
            props = tree.find("s:workbookPr", NS)
            epoch = MAC_EPOCH if props is not None and props.attrib.get("date1904") in {"1", "true"} else WINDOWS_EPOCH
            relations = _relationships(archive, workbook_path)
            entries = tree.findall("s:sheets/s:sheet", NS)
            sheet_names = [node.attrib["name"] for node in entries]
            records = []
            for node in tree.findall("s:definedNames/s:definedName", NS):
                scope_id = node.attrib.get("localSheetId")
                scope = sheet_names[int(scope_id)] if scope_id is not None and int(scope_id) < len(sheet_names) else None
                records.append({"name": node.attrib["name"], "value": node.text or "", "scope": scope})
            formats, strings = _styles(archive), _shared_strings(archive)
            sheets = {}
            for node in entries:
                name = node.attrib["name"]
                if name.casefold() == "base":
                    continue
                relation = relations.get(node.attrib.get(f"{{{DOCREL}}}id", ""))
                if relation is None or relation.get("TargetMode") == "External":
                    raise WorkbookReadError(f"Worksheet relationship unavailable: {name}")
                if not relation.get("Type", "").endswith("/worksheet"):
                    continue
                sheets[name] = _read_sheet(archive, name, relation["resolved_target"],
                                           node.attrib.get("state", "visible"), strings, formats, epoch)
            external_parts = [name for name in archive.namelist()
                              if name.startswith("xl/externalLinks/") and name.endswith(".xml")]
            calculation = tree.find("s:calcPr", NS)
            calculation_settings = dict(calculation.attrib) if calculation is not None else {}
    except (BadZipFile, KeyError, ET.ParseError) as exc:
        raise WorkbookReadError(f"Cannot read workbook {path.name}: {exc}") from exc
    per_sheet, unresolved, graph = _dependencies(sheets, sheet_names, records)
    base_present = any(name.casefold() == "base" for name in sheet_names)
    linked = sum(info["depends_on_base"] for info in per_sheet.values())
    mode = "alternate" if not per_sheet else "non_base" if not linked else "base" if linked == len(per_sheet) else "hybrid"
    issues = []
    if any(cell.get("data_type") == "f" for data in sheets.values() for cell in data["cells"].values()):
        issues.append({"code": "FORMULA_CACHE_FRESHNESS_UNKNOWN", "severity": "warning",
                       "message": "Directly extracted formula values are saved Excel caches. They were not recalculated and their freshness cannot be established from the file."})
    if unresolved:
        issues.append({"code": "UNRESOLVED_DEPENDENCIES", "severity": "warning", "count": len(unresolved),
                       "message": "Some formula dependencies cannot be resolved statically; classification is not fully verified."})
    if external_parts:
        issues.append({"code": "EXTERNAL_WORKBOOK_LINKS", "severity": "warning", "parts": external_parts,
                       "message": "External workbook links are preserved as source metadata; they are not opened or refreshed."})
    for status, code in (("unavailable", "MISSING_FORMULA_CACHES"), ("error", "SOURCE_EXCEL_ERRORS")):
        affected = [f"{sheet}!{address}" for sheet, data in sheets.items()
                    for address, cell in data["cells"].items() if cell["status"] == status]
        if affected:
            issues.append({"code": code, "severity": "warning", "count": len(affected), "cells": affected})
    if not include_support and per_sheet:
        sheets = {name: data for name, data in sheets.items() if name in per_sheet}
    result = {
        "input_file": path.name, "sha256": digest.hexdigest(), "sheet_names": sheet_names,
        "sheets": sheets, "classification": {
            "base_present": base_present, "mode": mode, "per_sheet": per_sheet,
            "unresolved": unresolved, "verified": not unresolved,
        }, "issues": issues,
        "defined_names": {((record["scope"] + "!") if record["scope"] else "") + record["name"]: record["value"] for record in records},
        "defined_name_records": records, "dependency_graph": graph,
        "calculation_settings": calculation_settings, "excel_epoch": epoch.isoformat(),
        "base_rows_read": False,
    }
    # Guarantee portable JSON before returning to folder processing.
    json.dumps(result, ensure_ascii=False, allow_nan=False)
    return result
