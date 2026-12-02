"""Development integration check: reference and genuine Base-only inputs agree.

This command writes aggregate JSON reports only. Keep the temporary Base-only
workbook outside the distributable package: it contains the user's records.
"""
from __future__ import annotations

import argparse
from collections import Counter
from datetime import datetime
import hashlib
import json
from pathlib import Path
import sys
import xml.etree.ElementTree as ET
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import openpyxl
from positive_balance_kpi.engine import Parameters, calculate
from validate_reference import EXPECTED_RUNTIME_UNAVAILABLE, ReferenceOracle, equivalent
from xlsx_subset import extract_single_sheet

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOCREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def base_xml(path):
    import posixpath
    with ZipFile(path) as archive:
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        base = next(s for s in workbook.find(f"{{{MAIN}}}sheets") if s.get("name") == "Base")
        relid = base.get(f"{{{DOCREL}}}id")
        target = next(r.get("Target") for r in rels if r.get("Id") == relid)
        part = posixpath.normpath(posixpath.join("xl", target)).lstrip("/")
        return archive.read(part)


def write_json(path, content):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(content, indent=2, ensure_ascii=False, allow_nan=False) + "\n", encoding="utf-8")


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("reference", type=Path)
    parser.add_argument("--base-only", type=Path, required=True)
    parser.add_argument("--sample-output", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--reporting-date", required=True)
    parser.add_argument("--stock-year", required=True, type=int)
    parser.add_argument("--currency", required=True)
    parser.add_argument("--country", required=True)
    parser.add_argument("--amount-unit", required=True, choices=("units", "thousands"))
    args = parser.parse_args(argv)
    if not args.base_only.exists():
        extract_single_sheet(args.reference, args.base_only)
    parameters = Parameters(datetime.fromisoformat(args.reporting_date), args.currency,
                            args.country, args.stock_year, args.amount_unit)
    full = calculate(args.reference, parameters)
    base_only = calculate(args.base_only, parameters)
    assertions = {
        "kpi_cells_sections_and_labels_identical": full["kpis"] == base_only["kpis"],
        "derived_date_helpers_identical": full["derived_date_helpers"] == base_only["derived_date_helpers"],
        "source_statistics_identical": full["source"]["statistics"] == base_only["source"]["statistics"],
        "issues_identical": full["issues"] == base_only["issues"],
        "completeness_identical": full["completeness"] == base_only["completeness"],
        "source_base_xml_identical": base_xml(args.reference) == base_xml(args.base_only),
        "runtime_reports_no_other_sheets_read": full["source"]["other_sheets_read"] is False and base_only["source"]["other_sheets_read"] is False,
    }
    workbook = openpyxl.load_workbook(args.base_only, read_only=True, data_only=False)
    try:
        sheet_names = workbook.sheetnames
        defined_names = list(workbook.defined_names)
    finally:
        workbook.close()
    assertions["only_base_sheet_present"] = sheet_names == ["Base"]
    assertions["no_defined_names"] = defined_names == []
    oracle = ReferenceOracle(args.reference)
    source_cells = {f"{s}!{address}" for s, cells in oracle.values.items()
                    if s.startswith("KPI_") for address in cells}
    output_cells = {f"{s}!{address}" for s, kpi in base_only["kpis"].items() for address in kpi["cells"]}
    placeholders = {"KPI_2!C20", "KPI_2!D20", "KPI_2!E20"}
    assertions["all_reference_kpi_cells_retained"] = source_cells <= output_cells
    assertions["only_expected_extra_manual_placeholders"] = output_cells - source_cells == placeholders
    assertions["no_unsupplied_manual_values_invented"] = all(
        base_only["kpis"]["KPI_2"]["cells"][address]["value"] is None
        for address in ("C20", "D20", "E20", "G34"))
    formula_comparison, literal_comparison = Counter(), Counter()
    for sheet, contents in oracle.values.items():
        if not sheet.startswith("KPI_"):
            continue
        for address in contents:
            counter = formula_comparison if (sheet, address) in oracle.formula_cells else literal_comparison
            cell = base_only["kpis"][sheet]["cells"].get(address)
            if cell is None:
                counter["missing_cell"] += 1
            elif cell["value"] is None:
                counter["expected_unavailable" if (sheet, address) in EXPECTED_RUNTIME_UNAVAILABLE else "unexpected_unavailable"] += 1
            else:
                independently_computed = oracle.display_value(sheet, address, oracle.cell(sheet, address))
                counter["match" if equivalent(independently_computed, cell["value"]) else "difference"] += 1
    assertions["all_available_formula_values_match_independent_oracle"] = not any(
        formula_comparison[k] for k in ("missing_cell", "unexpected_unavailable", "difference"))
    assertions["all_available_literal_values_match_reference"] = not any(
        literal_comparison[k] for k in ("missing_cell", "unexpected_unavailable", "difference"))
    status = "passed" if all(assertions.values()) else "failed"
    evidence = {
        "status": status,
        "reference_file": args.reference.name,
        "base_only_file": args.base_only.name,
        "reference_sha256": hashlib.sha256(args.reference.read_bytes()).hexdigest(),
        "base_only_sha256": hashlib.sha256(args.base_only.read_bytes()).hexdigest(),
        "base_worksheet_xml_sha256": hashlib.sha256(base_xml(args.base_only)).hexdigest(),
        "sheet_names": sheet_names,
        "defined_names": defined_names,
        "parameters": parameters.as_dict(),
        "manual_inputs_supplied": {},
        "assertions": assertions,
        "coverage": {
            "reference_nonempty_kpi_cells": len(source_cells),
            "source_kpi_formula_cells": sum(s.startswith("KPI_") for s, _ in oracle.formula_cells),
            "source_kpi_literal_cells": len(source_cells) - sum(s.startswith("KPI_") for s, _ in oracle.formula_cells),
            "runtime_kpi_cells": len(output_cells),
            "added_manual_placeholders": sorted(placeholders),
            "sections_per_kpi": {s: len(kpi["sections"]) for s, kpi in base_only["kpis"].items()},
        },
        "runtime_reference_comparison": {
            "kpi_formula_cells": dict(formula_comparison),
            "kpi_literal_cells": dict(literal_comparison),
            "explanation": "Unavailable results are restricted to the identified manual/historical inputs and their dependent formulas. All available original KPI cells match independently calculated reference values.",
        },
        "source_statistics": base_only["source"]["statistics"],
        "reader_metadata": base_only["source"]["reader"],
        "output_completeness": base_only["completeness"],
        "comparison_notes": [
            "Both conversions use only Base data; the reference KPI and supporting sheet values are never read by calculate().",
            "The independently evaluated reference-formula/cache comparison is in reference_validation.json.",
            "Input filenames differ by construction and are excluded from the equality check.",
            "Missing historical/manual inputs remain null in both conversions; no values were supplied for this check.",
            "The temporary Base-only workbook contains original user records and is excluded from the distributable package.",
        ],
    }
    write_json(args.sample_output, base_only)
    write_json(args.output, evidence)
    print(json.dumps({"status": status, "coverage": evidence["coverage"],
                      "statistics": evidence["source_statistics"],
                      "unavailable_cells": len(base_only["completeness"]["unavailable_cells"]),
                      "assertions": assertions}, indent=2))
    return 0 if status == "passed" else 1


if __name__ == "__main__":
    raise SystemExit(main())
