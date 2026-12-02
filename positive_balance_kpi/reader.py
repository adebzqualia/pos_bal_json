"""Stream the calculation inputs from the Base worksheet only.

This module deliberately opens formulas rather than their cached values. A
formula in a calculation input is an error: the reader never evaluates Excel
formulas and never obtains an input from another worksheet.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, time
from decimal import Decimal, InvalidOperation
from pathlib import Path
import math
import re
import unicodedata
import warnings
from typing import Any, Iterator, Mapping

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import CALENDAR_WINDOWS_1900, from_excel


class BaseDataError(ValueError):
    """A workbook cannot be safely interpreted as the expected Base inputs."""


@dataclass(frozen=True, slots=True)
class BaseRecord:
    row_number: int
    contract_number: Any
    amount: Decimal | None
    positive_date: datetime | None
    decision_status: str
    decision_date: datetime | None = None
    positive_date_kind: str = "valid"  # valid | blank | error | text


REQUIRED_FIELDS = ("amount", "positive_date", "decision_status")
HEADER_ALIASES = {
    "amount": ("Amount", "Montant"),
    "positive_date": (
        "Date of positive balance", "Date de solde créditeur",
        "Date du solde créditeur", "Date solde créditeur",
    ),
    "decision_status": (
        "Decision Status", "Statut de décision", "Statut de la décision",
        "Statut décision",
    ),
    "contract_number": (
        "Contract number", "Numéro de contrat", "Numéro contrat", "N° contrat",
    ),
    "decision_date": ("Date of decision", "Date de décision", "Date de la décision"),
}


def normalize_header(value: Any) -> str:
    """Normalize header spelling only; record category values stay unchanged."""
    if value is None:
        return ""
    value = unicodedata.normalize("NFKD", str(value)).casefold()
    value = "".join(c for c in value if not unicodedata.combining(c))
    return " ".join(re.findall(r"[a-z0-9]+", value))


_CURRENCY = r"(?:EUR|USD|GBP|CHF|CAD|AUD|JPY|CNY|SEK|NOK|DKK|PLN|[€$£¥])"
_CURRENCY_START = re.compile(r"^" + _CURRENCY + r"\s*", re.IGNORECASE)
_CURRENCY_END = re.compile(r"\s*" + _CURRENCY + r"$", re.IGNORECASE)


def parse_number(value: Any) -> Decimal | None:
    """Parse a native number or a French/international formatted amount.

    A single comma is decimal (``1,234`` means 1.234), as is a single dot.
    When both are present, the last separator is decimal and the other must
    form valid groups of three. Space, NBSP, narrow NBSP and apostrophe groups
    are accepted. Blank is None, never an invented zero.
    """
    if value is None:
        return None
    if isinstance(value, bool):
        raise BaseDataError("Boolean is not an amount")
    if isinstance(value, Decimal):
        result = value
    elif isinstance(value, (int, float)):
        result = Decimal(str(value))
    elif isinstance(value, str):
        text = unicodedata.normalize("NFKC", value).strip()
        if not text:
            return None
        text = text.replace("−", "-").replace("’", "'")
        text = _CURRENCY_START.sub("", text).strip()
        text = _CURRENCY_END.sub("", text).strip()
        negative = False
        if text.startswith("(") and text.endswith(")"):
            negative = True
            text = text[1:-1].strip()
            text = _CURRENCY_START.sub("", text).strip()
            text = _CURRENCY_END.sub("", text).strip()
        if text.endswith("-"):
            if negative:
                raise BaseDataError("Amount has multiple negative signs")
            negative = True
            text = text[:-1].strip()
        if text.startswith(("+", "-")):
            if negative:
                raise BaseDataError("Amount has multiple signs")
            negative = text[0] == "-"
            text = text[1:].strip()
            text = _CURRENCY_START.sub("", text).strip()
        if not text:
            raise BaseDataError("Amount has no digits")
        if re.fullmatch(r"\d+(?:[.,]\d+)?[eE][+-]?\d+", text):
            canonical = text.replace(",", ".")
        else:
            comma, dot = text.count(","), text.count(".")
            decimal_separator = None
            if comma and dot:
                decimal_separator = "," if text.rfind(",") > text.rfind(".") else "."
                if text.count(decimal_separator) != 1:
                    raise BaseDataError("Amount has multiple decimal separators")
            elif comma == 1:
                decimal_separator = ","
            elif dot == 1:
                decimal_separator = "."
            if decimal_separator:
                integer, fraction = text.rsplit(decimal_separator, 1)
                if not fraction.isascii() or not fraction.isdigit():
                    raise BaseDataError("Invalid amount fraction")
            else:
                integer, fraction = text, None
            integer = re.sub(r"\s+", " ", integer)
            if re.search(r"[ ,'\.]", integer):
                parts = re.split(r"[ ,'\.]", integer)
                if not (1 <= len(parts[0]) <= 3 and all(len(p) == 3 for p in parts[1:])):
                    raise BaseDataError("Invalid thousands grouping in amount")
                integer = "".join(parts)
            if not integer:
                integer = "0"  # .50 and ,50 are conventional decimal spellings.
            if not integer.isascii() or not integer.isdigit():
                raise BaseDataError("Amount is not a valid number")
            canonical = integer + ("." + fraction if fraction is not None else "")
        try:
            result = Decimal(("-" if negative else "") + canonical)
        except InvalidOperation as exc:
            raise BaseDataError("Amount is not a valid number") from exc
    else:
        raise BaseDataError("Amount must be numeric or a formatted numeric string")
    if not result.is_finite():
        raise BaseDataError("Non-finite amount is not supported")
    return result


def parse_date(value: Any, epoch: datetime = CALENDAR_WINDOWS_1900) -> datetime | None:
    """Parse an Excel serial, date/datetime, ISO timestamp or day-first date.

    Time-of-day is preserved because the source formulas use inclusive midnight
    month-end boundaries. Timezone-bearing strings are rejected, not converted.
    """
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if isinstance(value, bool):
        raise BaseDataError("Boolean is not a date")
    if isinstance(value, datetime):
        result = value
    elif isinstance(value, date):
        result = datetime.combine(value, time())
    elif isinstance(value, time):
        # A styled Excel serial below 1 is returned as time by openpyxl.
        result = datetime.combine(epoch.date(), value)
    elif isinstance(value, (int, float, Decimal)):
        number = float(value)
        if not math.isfinite(number):
            raise BaseDataError("Non-finite Excel date")
        try:
            result = from_excel(number, epoch)
            if isinstance(result, time):
                result = datetime.combine(epoch.date(), result)
        except (OverflowError, ValueError, TypeError) as exc:
            raise BaseDataError("Excel date serial is outside supported bounds") from exc
    elif isinstance(value, str):
        text = value.strip()
        result = None
        if re.fullmatch(r"[+-]?\d{5,7}(?:[.,]\d+)?", text):
            return parse_date(Decimal(text.replace(",", ".")), epoch)
        try:
            result = datetime.fromisoformat(text.replace("Z", "+00:00"))
        except ValueError:
            for fmt in (
                "%d/%m/%Y", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M",
                "%d-%m-%Y", "%d-%m-%Y %H:%M:%S", "%d.%m.%Y",
            ):
                try:
                    result = datetime.strptime(text, fmt)
                    break
                except ValueError:
                    pass
        if result is None:
            raise BaseDataError("Unrecognized date; use an Excel date, ISO date, or DD/MM/YYYY")
    else:
        raise BaseDataError("Unsupported date value type")
    if result.tzinfo is not None:
        raise BaseDataError("Timezone-aware dates are not supported by Excel comparison rules")
    return result


class BaseReader:
    """Context-managed, single-pass reader for the three used Base columns.

    ``column_map`` maps canonical names in HEADER_ALIASES to source header
    labels. Header normalization tolerates case, accents, punctuation and
    whitespace. Status text is preserved exactly. ``strict=False`` is an
    explicit opt-in to skip malformed rows and report every skipped-row count.
    Excel errors in the positive-date field are kept as kind='error'; this is
    necessary to preserve amount-only calculations and matches the reference.
    ``text_date_policy='exclude'`` preserves Excel text dates as kind='text'
    instead of interpreting them as numeric dates. ``ignore_optional_only_rows``
    ignores rows with no contract, amount, positive date or status, while
    recording their count. Both defaults retain the original reader behavior.
    """

    def __init__(
        self,
        path: str | Path,
        header_row: int | None = None,
        column_map: Mapping[str, str] | None = None,
        strict: bool = True,
        text_date_policy: str = "parse",
        ignore_optional_only_rows: bool = False,
    ) -> None:
        self.path = Path(path)
        if header_row is not None and (isinstance(header_row, bool) or not isinstance(header_row, int) or header_row < 1):
            raise BaseDataError("header_row must be a positive 1-based row number")
        self.header_row = header_row
        self.strict = strict
        if text_date_policy not in {"parse", "exclude"}:
            raise BaseDataError("text_date_policy must be parse or exclude")
        self.text_date_policy = text_date_policy
        self.ignore_optional_only_rows = ignore_optional_only_rows
        self.issues: list[dict[str, Any]] = []
        self._issue_index: dict[tuple[str, str], dict[str, Any]] = {}
        self._workbook = None
        self._worksheet = None
        self._iterated = False
        self._aliases = {k: {normalize_header(v) for v in values} for k, values in HEADER_ALIASES.items()}
        for field, label in (column_map or {}).items():
            if field not in HEADER_ALIASES:
                raise BaseDataError(f"Unknown canonical column name: {field}")
            if not isinstance(label, str) or not normalize_header(label):
                raise BaseDataError(f"Column mapping for {field} must be a nonempty header label")
            self._aliases[field] = {normalize_header(label)}
        owner: dict[str, str] = {}
        for field, aliases in self._aliases.items():
            for alias in aliases:
                if alias in owner and owner[alias] != field:
                    raise BaseDataError(f"Header mapping is ambiguous between {owner[alias]} and {field}")
                owner[alias] = field
        self._header_owner = owner
        self.metadata: dict[str, Any] = {
            "file": self.path.name,
            "sheets_read": ["Base"],
            "header_row": None,
            "columns": {},
            "rows_seen": 0,
            "data_rows": 0,
            "blank_rows": 0,
            "invalid_rows": 0,
            "header_rows_scanned": 0,
            "positive_date_errors": 0,
            "blank_positive_dates": 0,
            "blank_amounts": 0,
            "ignored_workbook_metadata_warnings": [],
            "strict": strict,
        }
        if text_date_policy == "exclude":
            self.metadata.update({"text_date_policy": "preserve_excel_type", "text_positive_dates": 0})
        if ignore_optional_only_rows:
            self.metadata["optional_only_rows"] = 0

    def __enter__(self) -> BaseReader:
        if self._workbook is not None:
            return self
        if self.path.suffix.lower() not in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
            raise BaseDataError("Use an OOXML Excel file (.xlsx or .xlsm); legacy .xls is unsupported")
        # A print-area defined name affects Excel printing only. It is not a
        # source column or a calculation dependency. Keep the known openpyxl
        # warning as provenance, while preserving all unrelated warnings.
        captured_warnings = []
        try:
            with warnings.catch_warnings(record=True) as captured_warnings:
                warnings.filterwarnings(
                    "always", message=r"^Print area cannot be set to Defined name: ",
                    category=UserWarning,
                )
                self._workbook = openpyxl.load_workbook(
                    self.path, read_only=True, data_only=False, keep_links=False,
                )
        finally:
            for notice in captured_warnings:
                message = str(notice.message)
                if (issubclass(notice.category, UserWarning) and
                        message.startswith("Print area cannot be set to Defined name: ")):
                    self.metadata["ignored_workbook_metadata_warnings"].append({
                        "code": "UNUSED_PRINT_AREA_IGNORED", "message": message,
                    })
                else:
                    warnings.warn_explicit(
                        notice.message, notice.category, notice.filename,
                        notice.lineno, source=notice.source,
                    )
        if "Base" not in self._workbook.sheetnames:
            self.close()
            raise BaseDataError("Workbook must contain a worksheet named exactly 'Base'")
        self._worksheet = self._workbook["Base"]
        # Do not trust stale worksheet dimension metadata from third-party exports.
        self._worksheet.reset_dimensions()
        self.metadata["excel_epoch"] = self._workbook.epoch.date().isoformat()
        self.metadata["date_system"] = "1904" if self._workbook.epoch.year == 1904 else "1900"
        return self

    def __exit__(self, *exc_info: Any) -> None:
        self.close()

    def close(self) -> None:
        if self._workbook is not None:
            self._workbook.close()
            self._workbook = None
            self._worksheet = None

    def _issue(self, code: str, message: str, row: int, field: str = "") -> None:
        key = (code, field)
        item = self._issue_index.get(key)
        if item is None:
            item = {"code": code, "severity": "warning", "field": field, "message": message, "count": 0, "row_samples": []}
            self._issue_index[key] = item
            self.issues.append(item)
        item["count"] += 1
        if len(item["row_samples"]) < 20:
            item["row_samples"].append(row)

    def _header_matches(self, row: Any) -> dict[str, list[int]]:
        matches: dict[str, list[int]] = {}
        for index, cell in enumerate(row):
            field = self._header_owner.get(normalize_header(cell.value))
            if field:
                matches.setdefault(field, []).append(index)
        return matches

    def __iter__(self) -> Iterator[BaseRecord]:
        if self._iterated:
            raise BaseDataError("A BaseReader is single-pass; construct another reader to read again")
        self._iterated = True
        owned_context = self._workbook is None
        if owned_context:
            self.__enter__()
        try:
            yield from self._records()
        finally:
            if owned_context:
                self.close()

    def _records(self) -> Iterator[BaseRecord]:
        assert self._worksheet is not None and self._workbook is not None
        columns = None
        best_row, best_fields = 0, set()
        epoch = self._workbook.epoch
        for row_number, row in enumerate(self._worksheet.iter_rows(), 1):
            if columns is None:
                self.metadata["header_rows_scanned"] += 1
                if self.header_row is not None and row_number < self.header_row:
                    continue
                matches = self._header_matches(row)
                found = set(matches).intersection(REQUIRED_FIELDS)
                if len(found) > len(best_fields):
                    best_row, best_fields = row_number, found
                if len(found) < len(REQUIRED_FIELDS):
                    if self.header_row is not None:
                        missing = ", ".join(f for f in REQUIRED_FIELDS if f not in found)
                        raise BaseDataError(f"Base row {row_number}: missing required headers: {missing}")
                    continue
                duplicates = [field for field, indices in matches.items() if len(indices) > 1]
                if duplicates:
                    raise BaseDataError(f"Base row {row_number}: duplicate headers: {', '.join(duplicates)}")
                columns = {field: indices[0] for field, indices in matches.items()}
                self.metadata["header_row"] = row_number
                self.metadata["columns"] = {
                    field: {"index": index + 1, "letter": get_column_letter(index + 1), "header": row[index].value}
                    for field, index in columns.items()
                }
                continue
            self.metadata["rows_seen"] += 1
            # A row with no values anywhere is not a contract; preserve all other rows.
            if not any(c.value is not None and c.value != "" for c in row):
                self.metadata["blank_rows"] += 1
                continue

            def cell_for(field: str) -> Any:
                index = columns.get(field)
                return row[index] if index is not None and index < len(row) else None

            def value_for(field: str) -> Any:
                cell = cell_for(field)
                return cell.value if cell is not None else None

            if self.ignore_optional_only_rows and not any(
                value_for(field) not in (None, "")
                for field in ("contract_number", "amount", "positive_date", "decision_status")
            ):
                self.metadata["optional_only_rows"] += 1
                self._issue("OPTIONAL_ONLY_ROWS_SKIPPED", "Row contains only optional fields; no contract or calculation input is present", row_number)
                continue

            current_field = ""
            try:
                for current_field in REQUIRED_FIELDS:
                    cell = cell_for(current_field)
                    if cell is not None and cell.data_type == "f":
                        raise BaseDataError("Formula inputs must be exported as values; cached values are never used")
                    if cell is not None and cell.data_type == "e" and current_field != "positive_date":
                        raise BaseDataError(f"Excel error in calculation input ({cell.value})")
                current_field = "amount"
                amount = parse_number(value_for("amount"))
                current_field = "positive_date"
                date_cell = cell_for("positive_date")
                if date_cell is not None and date_cell.data_type == "e":
                    positive_date, date_kind = None, "error"
                    self.metadata["positive_date_errors"] += 1
                    self._issue("EXCEL_ERROR_POSITIVE_DATE", "Excel date error retained for amount-only calculations and excluded from date comparisons", row_number, "positive_date")
                elif (self.text_date_policy == "exclude" and
                      isinstance(value_for("positive_date"), str) and
                      value_for("positive_date").strip()):
                    positive_date, date_kind = None, "text"
                    self.metadata["text_positive_dates"] += 1
                    self._issue("TEXT_POSITIVE_DATE_EXCLUDED", "Excel text date retained as text: excluded from numeric date criteria, still eligible for amount-only measures", row_number, "positive_date")
                else:
                    positive_date = parse_date(value_for("positive_date"), epoch)
                    date_kind = "blank" if positive_date is None else "valid"
                    if date_kind == "blank":
                        self.metadata["blank_positive_dates"] += 1
                current_field = "decision_status"
                status = value_for("decision_status")
                if status is None:
                    status = ""
                elif not isinstance(status, str):
                    self._issue("NON_TEXT_STATUS", "Non-text status retained as a nonblank category", row_number, "decision_status")
                    status = str(status)
                decision_date = None
                optional_date_cell = cell_for("decision_date")
                if optional_date_cell is not None and optional_date_cell.value is not None:
                    try:
                        if optional_date_cell.data_type in {"e", "f"}:
                            raise BaseDataError("Unused formula or error")
                        decision_date = parse_date(optional_date_cell.value, epoch)
                    except BaseDataError:
                        self._issue("UNUSED_DECISION_DATE", "Unparseable decision date ignored because no KPI formula uses this column", row_number, "decision_date")
                if amount is None:
                    self.metadata["blank_amounts"] += 1
                self.metadata["data_rows"] += 1
                yield BaseRecord(row_number, value_for("contract_number"), amount, positive_date, status, decision_date, date_kind)
            except BaseDataError as exc:
                self.metadata["invalid_rows"] += 1
                if self.strict:
                    raise BaseDataError(f"Base row {row_number}, {current_field}: {exc}") from exc
                self._issue("INVALID_ROW_SKIPPED", f"Invalid {current_field}; entire record skipped only because strict=False", row_number, current_field)
        if columns is None:
            missing = ", ".join(f for f in REQUIRED_FIELDS if f not in best_fields)
            location = f" (best candidate row {best_row})" if best_row else ""
            raise BaseDataError(f"Base header not found{location}; missing required headers: {missing}")
