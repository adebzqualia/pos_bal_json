"""Organize evaluated cells into the reference's six reported sections.

This module reads no workbook and performs no KPI aggregation. It describes
the audited layout and adds explicit periods to already evaluated cells.
Blank or merged metric positions remain ``not_reported`` rather than zero.
Original labels, including contradictory EUR/period labels, are preserved.
"""
from __future__ import annotations

from copy import deepcopy
from datetime import date, datetime
import re
from typing import Any


MONTH_END_DAYS = (31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)


def _serial(value: Any) -> Any:
    return value.isoformat() if isinstance(value, (date, datetime)) else value


def _midnight(year: int, month: int = 1, day: int = 1) -> str:
    return datetime(year, month, day).isoformat()


def _interval(start=None, end=None, *, end_inclusive=True) -> dict:
    """A missing bound is unbounded, not an unavailable source input."""
    return {
        "field": "Date of positive balance",
        "source_column": "Base!C:C",
        "start": _serial(start),
        "start_inclusive": True if start is not None else None,
        "end": _serial(end),
        "end_inclusive": end_inclusive if end is not None else None,
    }


def _annual(year: int) -> dict:
    return _interval(_midnight(year), _midnight(year, 12, 31))


def _monthly(year: int, month: int) -> dict:
    # Preserve the reference's fixed February-28 cutoff even in leap years.
    return _interval(_midnight(year, month), _midnight(year, month, MONTH_END_DAYS[month - 1]))


def _value(cells: dict, address: str):
    return cells.get(address, {}).get("value")


def _label(sheet: str, cells: dict, address: str) -> dict:
    value = _serial(_value(cells, address))
    return {"label": value, "display_label": cells.get(address, {}).get("display_value", value), "label_cell": address,
            "source_address": f"{sheet}!{address}"}


def _notes(sheet: str, cells: dict, addresses) -> list[dict]:
    return [{"text": _serial(_value(cells, address)), "source_cell": address,
             "source_address": f"{sheet}!{address}"} for address in addresses]


def _metric(sheet: str, cells: dict, address: str, unit=None, *, reason=None) -> dict:
    original = cells.get(address)
    # In KPI_2 B20/B21, the numeric column is occupied by the row label.
    # Other absent positions belong to empty cells or merged labels.
    label_position = original is not None and original.get("unit", {}).get("kind") in {"label", "date"}
    if original is None or reason is not None or label_position:
        result = {
            "value": None,
            "status": "not_reported",
            "unit": deepcopy(unit),
            "source_address": f"{sheet}!{address}",
            "reason": reason or ("position_contains_row_label" if label_position else "blank_or_merged_in_reference"),
        }
        return result
    result = deepcopy(original)
    result["source_address"] = f"{sheet}!{address}"
    # Preserve each aggregate's own boundaries. A single formula can contain
    # several predicates (e.g. count differences), so do not collapse them.
    periods = []
    for aggregate in original.get("aggregations", []):
        filters = [deepcopy(condition) for condition in aggregate.get("filters", [])
                   if condition.get("field") == "positive_date"]
        if filters:
            periods.append({"measure": aggregate.get("measure"), "date_predicates": filters})
    if periods:
        result["aggregation_periods"] = periods
    return result


def _column(sheet: str, cells: dict, column: str, header_row: int, *, unit=None, kind="period", period=None) -> dict:
    result = {"key": column, **_label(sheet, cells, f"{column}{header_row}"),
              "kind": kind, "unit": deepcopy(unit)}
    if period is not None:
        result["period"] = period
    return result


def _row(sheet: str, cells: dict, row: int, label_column: str, columns, *, kind="detail", units=None, period=None) -> dict:
    row_unit = next((cells[f"{col}{row}"].get("unit") for col in columns
                     if f"{col}{row}" in cells
                     and cells[f"{col}{row}"].get("unit", {}).get("kind") not in {"label", "date"}), None)
    result = {"id": f"row_{row}", **_label(sheet, cells, f"{label_column}{row}"),
              "kind": kind,
              "values": {col: _metric(sheet, cells, f"{col}{row}", (units or {}).get(col, row_unit),
                                      reason="merged_subheading" if kind == "subheading" else None)
                         for col in columns}}
    if period is not None:
        result["period"] = period
    return result


def _amount_unit(parameters) -> dict:
    return {"kind": "amount", "currency": parameters.currency,
            "scale": 1000 if parameters.amount_unit == "thousands" else 1}


COUNT_UNIT = {"kind": "count", "basis": "rows, not distinct contract numbers"}
MIXED_UNIT = {"kind": "mixed", "details": "See each value's unit."}


def _stock_sections(sheet, cells, parameters):
    year = parameters.stock_year
    sections = []
    for section_id, title_row, header_row, first_row, unit, note_cells in (
        ("stock_amount", 7, 9, 10, _amount_unit(parameters), ["D7"]),
        ("stock_contract_count", 15, 17, 18, COUNT_UNIT, []),
    ):
        columns = [_column(sheet, cells, "B", header_row, unit=unit, kind="total")]
        for month, col in enumerate("CDEFGHIJKLMN", 1):
            columns.append(_column(sheet, cells, col, header_row, unit=unit,
                                   period={"stock_year": year, "month": month,
                                           "date_bounds": _monthly(year, month),
                                           "reported_for_row": f"row_{first_row + 2}"}))
        rows = []
        for offset in range(4):
            number = first_row + offset
            period = (
                _interval(_midnight(2000), _midnight(year - 1), end_inclusive=False) if offset == 0
                else _annual(year - 1) if offset == 1
                else {"kind": "sum_of_reported_months", "year": year,
                      "month_cells": [f"{col}{number}" for col in "CDEFGHIJKLMN"],
                      "reporting_date_cutoff_applied": False} if offset == 2
                else {"kind": "sum_of_reported_rows", "rows": [f"row_{first_row + n}" for n in range(3)]}
            )
            rows.append(_row(sheet, cells, number, "A", "BCDEFGHIJKLMN",
                             kind="total" if offset == 3 else "detail",
                             units={col: unit for col in "BCDEFGHIJKLMN"}, period=period))
        sections.append({"id": section_id, "title": _value(cells, f"A{title_row}"),
                         "title_cell": f"A{title_row}", "table_range": f"A{header_row}:N{first_row + 3}",
                         "descriptions": _notes(sheet, cells, note_cells),
                         "row_header": _label(sheet, cells, f"A{header_row}"),
                         "columns": columns, "rows": rows})
    return sections


def _efficiency_sections(sheet, cells, helper, parameters):
    year = parameters.stock_year
    vintage_columns = [_column(sheet, cells, "B", 10, unit=MIXED_UNIT, kind="total")]
    vintage_periods = {
        "C": {
            "kind": "vintage_with_measure_specific_bounds",
            "stock": _interval(_midnight(2000), _midnight(year - 1), end_inclusive=False),
            "processed_refund_client_and_without_refund": _interval(None, _midnight(year - 1), end_inclusive=False),
            "processed_authority_refund": _interval(None, _midnight(year - 1, 12), end_inclusive=False),
        },
        "D": {"kind": "year", "year": year - 1, "date_bounds": _annual(year - 1)},
        "E": {
            "kind": "year_with_measure_specific_bounds", "year": year,
            "stock": {"kind": "sum_of_KPI_1_months", "source_cells": [f"KPI_1!{col}12" for col in "CDEFGHIJKLMN"],
                      "month_bounds": [_monthly(year, month) for month in range(1, 13)]},
            "processed": _annual(year),
        },
    }
    for col in "CDE":
        vintage_columns.append(_column(sheet, cells, col, 10, unit=MIXED_UNIT, period=vintage_periods[col]))
    vintage_rows = []
    for number in [*range(11, 19), 20, 21]:
        row = _row(sheet, cells, number, "B" if number in (20, 21) else "A", "BCDE",
                   kind="total" if number == 12 else "detail")
        if number in (13, 14, 15):
            row["breakdown_of"] = "row_12"
        if number == 20:
            row["period"] = {"relative_period": "M-1", "source": "explicit historical input"}
        vintage_rows.append(row)
    vintage = {"id": "efficiency_by_vintage", "title": _value(cells, "A7"), "title_cell": "A7",
               "table_range": "A9:E21", "descriptions": _notes(sheet, cells, ["C7"]),
               "groups": _notes(sheet, cells, ["A9", "B9"]),
               "columns": vintage_columns, "rows": vintage_rows}

    date_cells = helper.get("Date calculation", {}).get("cells", {})
    flow_columns = [_column(sheet, cells, "B", 26, unit=MIXED_UNIT, kind="total")]
    for index, col in enumerate("CDEFGH"):
        helper_row = index + 7
        start, end = _value(date_cells, f"E{helper_row}"), _value(date_cells, f"F{helper_row}")
        count_end = _value(date_cells, f"E{helper_row - 1}")
        label_value = _value(cells, f"{col}26")
        period = {
            "reported_date": _serial(label_value),
            "display_format": cells.get(f"{col}26", {}).get("number_format", "mmm-yy"),
            "offset_months": -index,
            "amount_date_bounds": _interval(start, end),
            "flow_count_date_bounds": _interval(start, count_end, end_inclusive=False),
            "blank_status_subtraction_date_bounds": _interval(start, end),
            "boundary_sources": {"start": f"Date calculation!E{helper_row}",
                                 "amount_end": f"Date calculation!F{helper_row}",
                                 "count_end_exclusive": f"Date calculation!E{helper_row - 1}"},
        }
        if index == 0:
            period["count_end_rule"] = "reporting date + one day"
        flow_columns.append(_column(sheet, cells, col, 26, unit=MIXED_UNIT, period=period))
    flow_rows = []
    for number in [27, 28, 30, 31, 32, *range(33, 41)]:
        row = _row(sheet, cells, number, "A", "BCDEFGH",
                   kind="subheading" if number == 32 else "total" if number == 30 else "detail")
        if number in (33, 34, 35):
            row["breakdown_of"] = "row_30"
        flow_rows.append(row)
    flow = {"id": "efficiency_by_month", "title": _value(cells, "A23"), "title_cell": "A23",
            "table_range": "A25:H40", "descriptions": _notes(sheet, cells, ["F23"]),
            "groups": _notes(sheet, cells, ["A25", "B25"]),
            "columns": flow_columns, "rows": flow_rows}
    return [vintage, flow]


def _decision_status_union(cells: dict, addresses) -> list[str]:
    """Describe the actual status population shared by the detail formulas.

    The engine exposes resolved comparisons in ``aggregations``. Read those
    rather than repeating an independent category rule in the layout. Quoted
    source literals only restore display capitalization after Excel-style
    case folding; they do not choose which categories enter the calculation.
    """
    population = None
    display_literals = {}
    for address in addresses:
        cell = cells[address]
        current = []
        aggregates = cell.get("aggregations", [])
        if not aggregates:
            raise ValueError(f"KPI_3!{address}: no resolved aggregation criteria for status metadata")
        for aggregate in aggregates:
            conditions = [condition for condition in aggregate.get("filters", [])
                          if condition.get("field") == "decision_status"]
            if len(conditions) != 1 or conditions[0].get("operator") != "=":
                raise ValueError(f"KPI_3!{address}: expected one explicit equality status criterion per aggregate")
            member = str(conditions[0]["value"]).casefold()
            if member not in current:
                current.append(member)
        if population is None:
            population = current
        elif set(current) != set(population):
            raise ValueError(f"KPI_3!{address}: detail formulas have inconsistent decision-status populations")
        for literal in re.findall(r'"((?:[^"]|"")*)"', cell.get("source_formula", "")):
            literal = literal.replace('""', '"')
            if literal.casefold() in current:
                display_literals.setdefault(literal.casefold(), literal)
    return [display_literals.get(member, member) for member in population or []]


def _balance_sections(sheet, cells, parameters):
    detail_addresses = [f"{col}{row}" for row in [*range(6, 11), *range(13, 23)] for col in "CD"]
    decision_statuses = _decision_status_union(cells, detail_addresses)
    units = {"C": COUNT_UNIT, "D": _amount_unit(parameters)}
    columns = [_column(sheet, cells, col, 4, unit=units[col], kind="measure") for col in "CD"]
    amount_rows = []
    bands = [(0, 1), (1, 10), (10, 100), (100, 1000), (1000, None)]
    for number in range(6, 12):
        row = _row(sheet, cells, number, "B", "CD", units=units, kind="total" if number == 11 else "detail")
        if number != 11:
            low, high = bands[number - 6]
            row["amount_band"] = {
                "raw_input_thresholds": True,
                "count": {"lower": low, "lower_inclusive": False, "upper": high,
                          "upper_inclusive": True if high is not None else None},
                "amount": {"lower": None if number == 6 else low,
                           "lower_inclusive": None if number == 6 else False,
                           "upper": high, "upper_inclusive": True if high is not None else None},
                "decision_statuses": deepcopy(decision_statuses),
            }
        amount_rows.append(row)
    history_rows = []
    first_year = int(_value(cells, "B14"))
    for number in range(13, 24):
        row = _row(sheet, cells, number, "B", "CD", units=units, kind="total" if number == 23 else "detail")
        if number == 13:
            row["period"] = _interval(None, _midnight(first_year), end_inclusive=False)
        elif number < 23:
            row["period"] = _annual(int(_value(cells, f"B{number}")))
        else:
            row["period"] = {"kind": "sum_of_reported_rows", "rows": [f"row_{r}" for r in range(13, 23)]}
        history_rows.append(row)
    common = {"descriptions": _notes(sheet, cells, ["A3"]),
              "reporting_date": {"value": _serial(_value(cells, "C3")), "source_cell": "C3", "used_as_global_filter": False},
              "filter": {"field": "Decision Status", "operator": "in", "values": decision_statuses,
                         "logical_operator": "or", "case_sensitive": False, "trim_whitespace": False,
                         "source": "resolved aggregation criteria in the detail formulas"},
              "columns": columns}
    return [
        {**deepcopy(common), "id": "balances_by_amount", "title": _value(cells, "A6"),
         "title_cell": "A6", "table_range": "B6:D11", "rows": amount_rows},
        {**deepcopy(common), "id": "balances_by_positive_balance_date", "title": _value(cells, "A13"),
         "title_cell": "A13", "table_range": "B13:D23", "fixed_history_years": [int(_value(cells, f"B{r}")) for r in range(14, 23)],
         "rows": history_rows},
    ]


def make_sections(sheet: str, cells: dict, helper: dict, parameters) -> list[dict]:
    """Return the original section/row/column structure without recalculating values."""
    if sheet == "KPI_1":
        return _stock_sections(sheet, cells, parameters)
    if sheet == "KPI_2":
        return _efficiency_sections(sheet, cells, helper, parameters)
    if sheet == "KPI_3":
        return _balance_sections(sheet, cells, parameters)
    raise ValueError(f"No audited section layout for {sheet!r}")
