"""File readers and matching engine for the local database checker."""

from __future__ import annotations

import csv
import io
import re
from collections import defaultdict, deque
from contextlib import ExitStack, closing, contextmanager
from dataclasses import dataclass, field, replace
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from functools import partial
from itertools import chain, islice
from pathlib import Path
from typing import BinaryIO, Callable, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ERROR_CODES
from openpyxl.cell.text import Text
from openpyxl.reader.excel import ExcelReader
from openpyxl.styles.stylesheet import apply_stylesheet
from openpyxl.worksheet._read_only import ReadOnlyWorksheet
from openpyxl.xml.constants import SHARED_STRINGS, SHEET_MAIN_NS
from openpyxl.xml.functions import iterparse

SUPPORTED_EXTENSIONS = {".csv", ".xlsx", ".xlsm"}
COMPARISON_VERSION = 29
CHCODE_ALIASES = ("chcode", "primary_key", "indexone_uid")
PHONE_ALIASES = ("mobilephone", "formattedmobile", "phonenumber", "mobilenumber",
                 "phone", "mobile", "contactnumber", "lastcalledno")
CUSTOMER_NAME_ALIASES = {"name", "fullname", "chname", "chnameformat", "firstname",
                         "middlename", "lastname", "surname", "givenname", "customername",
                         "customerfullname", "debtorname", "borrowername", "accountname", "casecustomername", "custname"}
MAYA_DATABASE_HEADERS = {"placement", "account number", "endo stat", "outsourced_case_id", "account_number",
                         "name", "last_name", "email_address", "product_name"}
HSBC_LAST_NAME_TITLE = re.compile(r"^(?:mr\.[ \t]*/[ \t]*ms\.|mr\.|ms\.)[ \t]+(?=\S)", re.IGNORECASE)


@dataclass
class Table:
    path: Path
    sheet: str
    headers: list[str]
    rows: list[tuple[int, tuple]]
    header_row: int | None = 1


@dataclass(frozen=True)
class ColumnMapping:
    file_column: str
    database_column: str
    comparison: str = "Text"


@dataclass(frozen=True)
class Source:
    path: Path
    sheet: str
    column: str
    mappings: tuple[ColumnMapping, ...] | None = None
    has_headers: bool = True
    detection_error: str = ""
    database_column: str = ""
    allow_unnamed_headers: bool = False
    match_any_field: bool = False
    header_row: int | None = None


@dataclass(frozen=True)
class Options:
    ignore_case: bool = True
    trim_spaces: bool = True
    mapped_fields: bool = False
    require_flow_stage: bool = False
    allow_missing_flow_stage: bool = False
    manual: bool = False


@dataclass(frozen=True, slots=True)
class LookupMatch:
    blast_row: int
    database_row: int
    blast_value: object
    database_value: object
    status: str
    database_column: str


@dataclass
class FileResult:
    source: Source
    headers: list[str]
    # Source row, status, matching database rows, original source values.
    records: list[tuple[int, str, str, tuple]]
    error: str = ""
    database_headers: list[str] = field(default_factory=list)
    missing_rows: list[tuple[int, tuple]] = field(default_factory=list)
    differences: list[tuple[int | None, int | None, str, object, object]] = field(default_factory=list)
    missing_columns: list[str] = field(default_factory=list)
    extra_columns: list[str] = field(default_factory=list)
    comparison_mode: str = "Full database copy"
    mappings: list[ColumnMapping] = field(default_factory=list)
    ignored_columns: list[str] = field(default_factory=list)
    unchecked_reasons: dict[str, str] = field(default_factory=dict)
    flow_stage_required: bool = False
    flow_stage_column: str = ""
    flow_stage: str = ""
    database_match_column: str = ""
    database_source: Source | None = None
    skipped_database_rows: list[int] = field(default_factory=list)
    validation_notes: list[str] = field(default_factory=list)
    cms_agent_names: dict[int, str] | None = None
    match_any_field: bool = False
    lookup_matches: list[LookupMatch] = field(default_factory=list, repr=False)

    @property
    def file_identifier(self) -> str:
        return self.flow_stage or self.source.path.name

    @property
    def file_identifier_column(self) -> str:
        return self.flow_stage_column or "Filename"

    def count(self, status: str) -> int:
        if status == "MISSING FROM FILE":
            return len(self.missing_rows)
        return sum(record[1] == status for record in self.records)

    @property
    def verdict(self) -> str:
        if self.error:
            return "ERROR"
        if self.comparison_mode == "Uploaded rows":
            if self.records and all(row[1] == "MATCHED" for row in self.records):
                partial = self.match_any_field and bool(self.differences)
                return "EXACT MATCH" if self.flow_stage_required and not partial else "MAPPED ROWS MATCH"
            return "ROW ISSUES"
        if (self.missing_rows or self.missing_columns or self.extra_columns
                or any(record[1] != "MATCHED" for record in self.records)):
            return "DIFFERENT ROWS"
        return "SAME ROWS"


class Cancelled(Exception):
    pass


def _validate(path: Path, *, require_file: bool = True) -> None:
    if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise ValueError("Choose an .xlsx, .xlsm, or .csv file. Convert older .xls files to .xlsx first.")
    if require_file and not path.is_file():
        raise ValueError(f"File no longer exists: {path.name}")


@contextmanager
def _excel_metadata(source: Path | BinaryIO):
    reader = ExcelReader(source, read_only=True, data_only=True, keep_links=False)
    with reader.archive:
        reader.read_manifest()
        reader.read_workbook()
        sheets = {sheet.name: rel for sheet, rel in reader.parser.find_sheets() if rel.target in reader.valid_files}
        yield reader, sheets


def sheet_names(path: Path, *, source: BinaryIO | None = None) -> list[str]:
    _validate(path, require_file=source is None)
    if path.suffix.lower() == ".csv":
        return ["CSV"]
    with _excel_metadata(source if source is not None else path) as (_, sheets):
        return list(sheets)


def _has_chcode(values: Iterable) -> bool:
    return any(str(value).strip().casefold() == "chcode" for value in values if value is not None)


def _header_names(values: Iterable) -> set[str]:
    return {str(value).strip().casefold() for value in values if value is not None}


def chcode_columns(headers: Iterable[str]) -> list[str]:
    """Find CHCODE aliases in priority order while preserving source names."""
    headers = list(headers)
    return [header for alias in CHCODE_ALIASES for header in headers
            if header.strip().casefold() == alias]


def phone_column(headers: Iterable[str]) -> str:
    """Find a named phone column, accepting spaces, underscores and letter case."""
    names = {re.sub(r"[^a-z0-9]", "", header.casefold()): header for header in headers}
    return next((names[alias] for alias in PHONE_ALIASES if alias in names), "")


def is_datagrid_database(headers: Iterable) -> bool:
    """Recognize the supported DataGrid schema, rather than an arbitrary key name."""
    names = _header_names(headers)
    return {"name", "old i.c.", "account no.", "email"}.issubset(names)


def is_datagrid_phone_database(headers: Iterable) -> bool:
    """DataGrid contact exports can contain Phone instead of Email."""
    return {"name", "old i.c.", "account no.", "phone"}.issubset(_header_names(headers))


def is_datagrid_balance_viber_blast(headers: Iterable) -> bool:
    """Phone-identified HIGH/LOW BAL exports; exclude debtor-ID templates."""
    names = _header_names(headers)
    return ({"fullname", "firstname", "lastname", "phone", "chcode", "ob", "monthly",
             "terms", "promo", "level"}.issubset(names)
            and not names.intersection({"debtor", "debtorid", "debtor id", ""})
            and not any(name.startswith("unnamed column ") for name in names))


def is_salad_endo_database(headers: Iterable) -> bool:
    """Recognize SBF SALAD and regular PL endorsement source columns."""
    return {"caseno", "caseaccountno", "casecustomername", "casecustomeremail", "collector"}.issubset(
        _header_names(headers))


def is_salad_ml_database(headers: Iterable) -> bool:
    """SALAD master list; customer identity comes from its Old IC identifier."""
    return {"uid code/old ic", "caseno", "caseaccountno", "casebaseaccountno",
            "casecustomername", "casecustomeremail"}.issubset(_header_names(headers))


def is_cimb_database(headers: Iterable) -> bool:
    """CIMB account master, including its ACTIVE and pulled-out worksheets."""
    return {"loan account no.", "cust_name", "email address", "placement"}.issubset(_header_names(headers))


def is_cimb_email_blast(headers: Iterable) -> bool:
    return {"email", "name", "primary_key", "product"}.issubset(_header_names(headers))


def is_maya_database(headers: Iterable) -> bool:
    return MAYA_DATABASE_HEADERS.issubset(_header_names(headers))


def is_maya_email_pair(file_headers: Iterable, database_headers: Iterable) -> bool:
    return (is_maya_database(database_headers)
            and {"primary_key", "email", "name"}.issubset(_header_names(file_headers)))


def _is_maya_campaign_name(mapping: ColumnMapping) -> bool:
    return (mapping.comparison == "Text" and mapping.file_column.casefold() == "name"
            and mapping.database_column.casefold() == "name")


def is_bpi_xdays_database(headers: Iterable) -> bool:
    return {"account number", "customer name", "email address", "past due amount",
            "next due date", "days past due", "due date", "classification"}.issubset(_header_names(headers))


def is_bpi_xdays_email_pair(file_headers: Iterable, database_headers: Iterable) -> bool:
    return ({"lan", "name", "email", "ob", "classification", "primary_key"}.issubset(_header_names(file_headers))
            and is_bpi_xdays_database(database_headers))


def is_mbtc_woff_database(headers: Iterable) -> bool:
    return {"acc num", "ob", "max discount", "placement", "emails"}.issubset(_header_names(headers))


def is_mbtc_woff_email_pair(file_headers: Iterable, database_headers: Iterable) -> bool:
    return (is_mbtc_woff_database(database_headers)
            and {"primary_key", "email", "ob", "max_disc"}.issubset(_header_names(file_headers)))


def is_scientific_identifier(value) -> bool:
    return bool(re.fullmatch(r"[+-]?[0-9]+(?:\.[0-9]+)?[eE][+-]?[0-9]+", str(value or "").strip()))


def is_datagrid_email_blast(headers: Iterable) -> bool:
    """Recognize email-blast fields that have DataGrid counterparts."""
    names = _header_names(headers)
    return ({"email", "chname", "accountnumber"}.issubset(names)
            and bool(set(CHCODE_ALIASES[1:]) & names))


def is_datagrid_salad_email_blast(headers: Iterable) -> bool:
    """Recognize SALAD email exports with agent assignments and payment offers."""
    headers = list(headers)
    return (is_datagrid_email_blast(headers)
            and {"agentcode", "agentname", "ob", "criteria", "monthly1", "monthly2",
                 "monthly3", "amount1", "amount2", "amount3"}.issubset(_header_names(headers)))


def is_datagrid_viber_blast(headers: Iterable) -> bool:
    """Recognize SALAD Viber exports whose CHCode contains campaign labels."""
    return {"fullname", "firstname", "lastname", "phone", "chcode", "ob", "monthly",
            "terms", "promo", "level endo"}.issubset(_header_names(headers))


def is_datagrid_pl_viber_blast(headers: Iterable) -> bool:
    """Recognize PL Viber exports whose Debtorid identifies the customer."""
    return {"fullname", "firstname", "lastname", "phone", "chcode", "ob", "monthly",
            "terms", "promo", "level", "debtorid"}.issubset(_header_names(headers))


def is_cbs_apd_email_blast(headers: Iterable) -> bool:
    """Recognize the CBS APD layout whose primary_key contains the CHCODE."""
    names = _header_names(headers)
    return is_datagrid_email_blast(names) and {"primary_key", "campaignbucket"}.issubset(names)


def match_column(headers: Iterable[str], database_headers: Iterable[str] | None = None) -> str:
    """Select the lookup column, using the database schema for account blasts."""
    headers = list(headers)
    database_headers = list(database_headers) if database_headers is not None else None
    if is_cimb_database(headers):
        return next(header for header in headers if header.strip().casefold() == "loan account no.")
    if database_headers is not None and is_cimb_database(database_headers) and is_cimb_email_blast(headers):
        return next(header for header in headers if header.strip().casefold() == "primary_key")
    if is_mbtc_woff_database(headers):
        return find_header(headers, "ACC NUM")
    if database_headers is not None and is_mbtc_woff_email_pair(headers, database_headers):
        return find_header(headers, "primary_key")
    if is_maya_database(headers):
        return find_header(headers, "ACCOUNT NUMBER")
    if database_headers is not None and is_maya_email_pair(headers, database_headers):
        return find_header(headers, "primary_key")
    if is_bpi_xdays_database(headers):
        return next(header for header in headers if header.strip().casefold() == "account number")
    if database_headers is not None and is_bpi_xdays_email_pair(headers, database_headers):
        return next(header for header in headers if header.strip().casefold() == "lan")
    if is_salad_ml_database(headers):
        return next(header for header in headers if header.strip().casefold() == "uid code/old ic")
    if is_datagrid_pl_viber_blast(headers):
        return next(header for header in headers if header.strip().casefold() == "debtorid")
    if is_datagrid_viber_blast(headers) or is_datagrid_balance_viber_blast(headers):
        return next(header for header in headers if header.strip().casefold() == "phone")
    for header in headers:
        if header.strip().casefold() == "chcode":
            return header
    if is_datagrid_database(headers) or is_datagrid_phone_database(headers):
        return next(header for header in headers if header.strip().casefold() == "old i.c.")
    if is_salad_endo_database(headers):
        return next(header for header in headers if header.strip().casefold() == "caseaccountno")
    if (database_headers is not None and not _has_chcode(database_headers)
            and is_salad_endo_database(database_headers)
            and {"email", "chname", "accountnumber"}.issubset(_header_names(headers))):
        return next(header for header in headers if header.strip().casefold() == "accountnumber")
    if is_datagrid_email_blast(headers):
        keys = ("primary_key", "indexone_uid") if is_cbs_apd_email_blast(headers) else ("indexone_uid", "primary_key")
        for expected in keys:
            for header in headers:
                if header.strip().casefold() == expected:
                    return header
    aliases = chcode_columns(headers)
    return aliases[0] if aliases else ""


def is_salad_endo_pair(file_headers: Iterable[str], database_headers: Iterable[str],
                       file_key: str | None = None, database_key: str | None = None) -> bool:
    file_headers, database_headers = list(file_headers), list(database_headers)
    file_key = match_column(file_headers, database_headers) if file_key is None else file_key
    database_key = match_column(database_headers) if database_key is None else database_key
    return (not _has_chcode(file_headers) and not _has_chcode(database_headers)
            and is_salad_endo_database(database_headers)
            and {"email", "chname", "accountnumber"}.issubset(_header_names(file_headers))
            and file_key.strip().casefold() == "accountnumber"
            and database_key.strip().casefold() == "caseaccountno")


def is_datagrid_pair(file_headers: Iterable[str], database_headers: Iterable[str],
                     file_key: str | None = None, database_key: str | None = None) -> bool:
    """Allow the stage-less layout only with its corresponding DataGrid database."""
    file_headers, database_headers = list(file_headers), list(database_headers)
    file_key = match_column(file_headers) if file_key is None else file_key
    database_key = match_column(database_headers) if database_key is None else database_key
    return (not _has_chcode(file_headers) and not _has_chcode(database_headers)
            and is_datagrid_email_blast(file_headers) and is_datagrid_database(database_headers)
            and file_key.strip().casefold() in CHCODE_ALIASES[1:]
            and database_key.strip().casefold() == "old i.c.")


def is_datagrid_viber_pair(file_headers: Iterable[str], database_headers: Iterable[str],
                           file_key: str | None = None, database_key: str | None = None) -> bool:
    file_headers, database_headers = list(file_headers), list(database_headers)
    file_key = match_column(file_headers) if file_key is None else file_key
    database_key = match_column(database_headers) if database_key is None else database_key
    return (is_datagrid_viber_blast(file_headers) and is_datagrid_database(database_headers)
            and "last called no." in _header_names(database_headers)
            and file_key.strip().casefold() == "phone"
            and database_key.strip().casefold() in {"old i.c.", "last called no."})


def is_datagrid_pl_viber_pair(file_headers: Iterable[str], database_headers: Iterable[str],
                              file_key: str | None = None, database_key: str | None = None) -> bool:
    file_headers, database_headers = list(file_headers), list(database_headers)
    file_key = match_column(file_headers) if file_key is None else file_key
    database_key = match_column(database_headers) if database_key is None else database_key
    return (is_datagrid_pl_viber_blast(file_headers) and is_datagrid_database(database_headers)
            and {"last called no.", "debtor id"}.issubset(_header_names(database_headers))
            and file_key.strip().casefold() == "debtorid"
            and database_key.strip().casefold() in {"old i.c.", "debtor id"})


def balance_viber_database_fields(headers: Iterable[str]) -> dict[str, tuple[str, str]]:
    """Fixed fields for each DataGrid balance export; never choose by value overlap."""
    headers = list(headers)
    names = _header_names(headers)
    if is_datagrid_phone_database(headers):
        if not {"ob", "level"}.issubset(names):
            return {}
        return {"fullname": ("Name", "Text"), "phone": ("Phone", "Phone"),
                "ob": ("OB", "Number"), "level": ("Level", "Text")}
    if is_datagrid_database(headers) and {"last called no.", "balance"}.issubset(names):
        return {"fullname": ("Name", "Text"), "phone": ("Last Called No.", "Phone"),
                "ob": ("Balance", "Number")}
    return {}


def is_datagrid_balance_viber_pair(file_headers: Iterable[str], database_headers: Iterable[str],
                                   file_key: str | None = None, database_key: str | None = None) -> bool:
    file_headers, database_headers = list(file_headers), list(database_headers)
    file_key = match_column(file_headers) if file_key is None else file_key
    database_key = match_column(database_headers) if database_key is None else database_key
    fields = balance_viber_database_fields(database_headers)
    return (is_datagrid_balance_viber_blast(file_headers) and bool(fields)
            and file_key.strip().casefold() == "phone"
            and database_key.strip().casefold() in {"old i.c.", fields["phone"][0].casefold()})


def is_hsbc_mobile_blast(headers: Iterable[str]) -> bool:
    names = _header_names(headers)
    return ({"chcode", "chname", "lastname", "producttype"}.issubset(names)
            and bool(names & {"formatted mobile", "mobile"}))


def is_hsbc_sms_discount_blast(headers: Iterable[str]) -> bool:
    """Named customer fields identify the layout; unnamed helpers are not mappings."""
    headers = list(headers)
    return is_hsbc_mobile_blast(headers) and "discount" in _header_names(headers)


def is_hsbc_mobile_pair(file_headers: Iterable[str], database_headers: Iterable[str],
                        file_key: str | None = None, database_key: str | None = None) -> bool:
    """Recognize the HSBC mobile blast and the database fields it validates."""
    file_headers, database_headers = list(file_headers), list(database_headers)
    file_key = match_column(file_headers) if file_key is None else file_key
    database_key = match_column(database_headers) if database_key is None else database_key
    return (is_hsbc_mobile_blast(file_headers)
            and {"chcode", "mobile phone", "name", "last name", "prod type"}.issubset(
                _header_names(database_headers))
            and file_key.strip().casefold() == "chcode"
            and database_key.strip().casefold() == "chcode")


def is_filename_identified_pair(file_headers: Iterable[str], database_headers: Iterable[str],
                                file_key: str | None = None, database_key: str | None = None) -> bool:
    """Supported mapped layouts may use filenames when FLOW_STAGE is absent."""
    file_headers, database_headers = list(file_headers), list(database_headers)
    return (is_datagrid_pair(file_headers, database_headers, file_key, database_key)
            or is_datagrid_balance_viber_pair(file_headers, database_headers, file_key, database_key)
            or is_datagrid_viber_pair(file_headers, database_headers, file_key, database_key)
            or is_datagrid_pl_viber_pair(file_headers, database_headers, file_key, database_key)
            or is_salad_endo_pair(file_headers, database_headers, file_key, database_key)
            or is_hsbc_mobile_pair(file_headers, database_headers, file_key, database_key)
            or is_maya_email_pair(file_headers, database_headers)
            or is_bpi_xdays_email_pair(file_headers, database_headers)
            or is_mbtc_woff_email_pair(file_headers, database_headers)
            or (is_cimb_database(database_headers) and is_cimb_email_blast(file_headers)))


def _has_supported_header(values: Iterable) -> bool:
    values = list(values)
    names = _header_names(values)
    identifier_layout = bool(names & set(CHCODE_ALIASES[1:])) and bool(
        names & {"flow_stage", "name", "email", "chname", "accountnumber"})
    return (_has_chcode(values) or bool(phone_column(names)) or is_datagrid_database(values)
            or is_datagrid_email_blast(values) or is_salad_endo_database(values) or is_salad_ml_database(values)
            or is_cimb_database(values) or is_maya_database(values) or is_bpi_xdays_database(values)
            or is_mbtc_woff_database(values)
            or {"email", "chname", "accountnumber"}.issubset(names) or identifier_layout)


def _is_datagrid_total(headers: list[str], records: list[tuple[int, tuple]]) -> bool:
    """Identify a final count-and-sums footer without hiding blank-key accounts."""
    if not (is_datagrid_database(headers) or is_datagrid_phone_database(headers)) or len(records) < 2:
        return False
    names = [name.casefold() for name in headers]
    if "no" not in names:
        return False
    footer = records[-1][1]
    amount_columns = {"amount referred", "balance", "ptp amount", "monthly instalment",
                      "last payment amount (uploaded to volare)"}
    populated = {index for index, value in enumerate(footer)
                 if value is not None and str(value).strip()}
    count_position = names.index("no")
    # This export can put a cached lookup error in its contact total cell.
    # Only allow that marker on a footer whose count and every sum reconcile.
    error_cells = {index for index in populated
                   if names[index] in {"email", "phone", "last called no."}
                   and str(footer[index]).strip() == "#N/A"}
    amounts = populated - {count_position} - error_cells
    if (count_position not in populated or not amounts
            or any(names[index] not in amount_columns for index in amounts)):
        return False

    def number(value):
        return Decimal(str(value).strip().replace(",", ""))

    try:
        if number(footer[count_position]) != len(records) - 1:
            return False
        for index in amounts:
            total = sum((number(values[index]) for _, values in records[:-1]
                         if values[index] is not None and str(values[index]).strip()), Decimal(0))
            if not total.is_finite() or total != number(footer[index]):
                return False
    except (InvalidOperation, ValueError):
        return False
    return True


def _table(path: Path, sheet: str, rows: Iterable, *, has_headers: bool = True,
           headers_only: bool = False, allow_unnamed_headers: bool = False,
           allow_single_column: bool = False, selected_headers: set[str] | None = None,
           header_row: int | None = None) -> Table:
    iterator = iter(rows)
    if header_row is not None:
        if header_row < 1 or not has_headers:
            raise ValueError("Choose a positive header row number for a file with headers.")
        iterator = islice(iterator, header_row - 1, None)
    first = next(iterator, None)
    if first is None:
        if header_row is not None:
            raise ValueError(f"{path.name}: header row {header_row} is outside the selected sheet.")
        raise ValueError(f"{path.name}: the selected sheet is empty.")
    if not has_headers:
        records = []
        width = 0
        for number, values in enumerate(chain((first,), iterator), 1):
            values = tuple(values)
            if any(value is not None and str(value).strip() for value in values):
                width = max(width, len(values))
                records.append((number, values))
        if not records:
            raise ValueError(f"{path.name}: the selected sheet is empty.")
        if width < 2 and not allow_single_column:
            raise ValueError(f"{path.name}: headerless files need at least two columns; CHCODE must be in column B.")
        from openpyxl.utils import get_column_letter
        headers = ["CHCODE" if index == 2 else f"Column {get_column_letter(index)}"
                   for index in range(1, width + 1)]
        return Table(path, sheet, headers,
                     [] if headers_only else
                     [(number, values + (None,) * (width - len(values))) for number, values in records],
                     header_row=None)
    explicit_header = header_row is not None
    header_row = header_row or 1
    if not explicit_header and not _has_supported_header(first):
        preamble = []
        for number, values in enumerate(iterator, 2):
            if _has_supported_header(values):
                first = values
                header_row = number
                break
            preamble.append(values)
        else:
            # Keep the generic reader's missing-key behavior for unknown layouts.
            iterator = iter(preamble)
    # Keep internal empty headers so column positions never shift.
    headers = [str(value).strip() if value is not None else "" for value in first]
    declared_width = len(headers)
    while headers and not headers[-1]:
        headers.pop()
    allow_unnamed_headers = (allow_unnamed_headers or is_salad_ml_database(headers)
                             or is_hsbc_sms_discount_blast(headers))
    if allow_unnamed_headers and headers:
        # Infer only visible column labels, never values or column positions.
        # Buffering also gives headers-only inspection the same actual width as
        # the eventual check when trailing unnamed columns contain data.
        buffered = [] if headers_only and explicit_header else [tuple(values) for values in iterator]
        width = max(len(headers), declared_width)
        for values in buffered:
            width = max(width, next((index + 1 for index in range(len(values) - 1, -1, -1)
                                     if values[index] is not None and str(values[index]).strip()), 0))
        headers.extend([""] * (width - len(headers)))
        from openpyxl.utils import get_column_letter
        headers = [name or f"Unnamed column {get_column_letter(index + 1)}"
                   for index, name in enumerate(headers)]
        iterator = iter(buffered)
    if not headers or any(not header for header in headers):
        raise ValueError(f"{path.name}: header row {header_row} must contain a name for every data column.")
    # Real database exports repeat names. Preserve every position and give later
    # occurrences visible suffixes; the first CHCODE remains the primary key.
    used = set()
    for index, name in enumerate(headers):
        candidate = name
        occurrence = 2
        while candidate.casefold() in used:
            candidate = f"{name} [{occurrence}]"
            occurrence += 1
        headers[index] = candidate
        used.add(candidate.casefold())
    records = []
    if headers_only:
        return Table(path, sheet, headers, records, header_row=header_row)
    positions = [index for index, header in enumerate(headers)
                 if selected_headers is not None and header.casefold() in selected_headers]
    for number, values in enumerate(iterator, header_row + 1):
        values = tuple(values)
        if any(value is not None and str(value).strip() for value in values):
            if any(value is not None and str(value).strip() for value in values[len(headers):]):
                raise ValueError(f"{path.name}: row {number} contains data under an unnamed column.")
            if selected_headers is None:
                row = values[:len(headers)] + (None,) * max(0, len(headers) - len(values))
            else:
                row = tuple(values[index] if index < len(values) else None for index in positions)
            records.append((number, row))
    if selected_headers is not None:
        headers = [headers[index] for index in positions]
    if not explicit_header and _is_datagrid_total(headers, records):
        records.pop()
    return Table(path, sheet, headers, records, header_row=header_row)


def _sniff_csv_dialect(sample):
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        return csv.excel


def _read_csv_header(path: Path, source: BinaryIO, header_row: int) -> Table:
    for encoding in ("utf-8-sig", "cp1252"):
        source.seek(0)
        stream = io.TextIOWrapper(source, encoding=encoding)
        try:
            for _ in islice(stream, header_row - 1):
                pass
            dialect = _sniff_csv_dialect(stream.read(65536))
            stream.seek(0)
            rows = csv.reader(stream, dialect, quotechar='"', doublequote=True)
            return _table(path, "CSV", rows, headers_only=True, allow_unnamed_headers=True, header_row=header_row)
        except UnicodeDecodeError:
            if encoding == "cp1252":
                raise
        finally:
            stream.detach()


def _iter_excel_strings(source):
    string_tag = f"{{{SHEET_MAIN_NS}}}si"
    for _, element in iterparse(source):
        if element.tag == string_tag:
            text = Text.from_tree(element).content.replace("x005F_", "")
            element.clear()
            yield text


class _LazyExcelStrings:
    """Resolve shared-string indices as the selected worksheet reaches them."""

    def __init__(self, source):
        self.values = []
        self.remaining = _iter_excel_strings(source)

    def __getitem__(self, index):
        needed = index + 1 - len(self.values)
        if needed > 0:
            self.values.extend(islice(self.remaining, needed))
        return self.values[index]


class _StreamingWorksheet(ReadOnlyWorksheet):
    def _get_size(self):
        # The table reader uses actual cells. A sheet without a dimension tag
        # would otherwise be scanned to the end before reading any rows.
        pass


_STYLED_SHEET_MIN_BYTES = 16 * 1024 * 1024
_STYLE_ONLY_ROWS = re.compile(rb'(?:<row r="[1-9][0-9]*"[^<>]*>(?:<c\b[^<>]*/>)*</row>)+(?=<row r="[1-9][0-9]*")')


class _WorksheetFilterFallback(Exception):
    pass


class _StyleOnlyRowFilter:
    """Skip serialized empty rows while keeping openpyxl's cell decoding."""

    def __init__(self, source):
        self.source = source
        self.buffer = bytearray()
        self.tail = b""
        self.in_rows = False
        self.finished_rows = False

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.source.close()

    def _filter_chunk(self, chunk):
        if self.finished_rows:
            return chunk
        previous = self.tail
        self.tail = chunk[-len(b"</sheetData>"):]
        markup = previous[-1:] + chunk
        if not previous:
            markup = markup.removeprefix(b"\xef\xbb\xbf")
            if markup.startswith(b"<?xml "):
                markup = markup.partition(b"?>")[2]
        # Markup such as CDATA can contain literal XML tags. Let the normal
        # reader handle these documents without byte filtering.
        if b"<!" in markup or b"<?" in markup:
            raise _WorksheetFilterFallback
        start = 0
        if not self.in_rows:
            marker = chunk.find(b"<sheetData>")
            if marker < 0:
                return chunk
            self.in_rows = True
            start = marker + len(b"<sheetData>")
        end = (previous + chunk).find(b"</sheetData>")
        if end >= 0:
            self.finished_rows = True
            end = max(0, end - len(previous))
        else:
            end = len(chunk)
        # The lookahead keeps the row counter correct even when an export
        # omits row numbers later. Rows crossing chunk boundaries are intact.
        return chunk[:start] + _STYLE_ONLY_ROWS.sub(b"", chunk[start:end]) + chunk[end:]

    def read(self, size=-1):
        while size < 0 or len(self.buffer) < size:
            chunk = self.source.read(1024 * 1024)
            if not chunk:
                break
            self.buffer.extend(self._filter_chunk(chunk))
        stop = len(self.buffer) if size < 0 else size
        data = bytes(self.buffer[:stop])
        del self.buffer[:stop]
        return data


class _FilteredWorksheet(_StreamingWorksheet):
    def _get_source(self):
        return _StyleOnlyRowFilter(super()._get_source())


@contextmanager
def _open_excel_worksheet(path: Path, source: BinaryIO, sheet: str | None):
    with _excel_metadata(source) as (reader, sheets), ExitStack() as strings:
        selected = sheet or next(iter(sheets), None)
        if selected not in sheets:
            raise ValueError(f"Sheet '{selected}' no longer exists in {path.name}.")
        rel = sheets[selected]
        if "chartsheet" in rel.Type:
            raise ValueError(f"Sheet '{selected}' does not contain cells.")
        part = reader.package.find(SHARED_STRINGS)
        shared = _LazyExcelStrings(strings.enter_context(reader.archive.open(part.PartName[1:]))) if part else []
        apply_stylesheet(reader.archive, reader.wb)
        yield list(sheets), _StreamingWorksheet(reader.wb, selected, rel.target, shared)


def preview_header(path: Path, source: BinaryIO, sheet: str | None, header_row: int) -> tuple[list[str], Table]:
    """Read worksheet metadata and the selected header without loading the table."""
    _validate(path, require_file=False)
    if header_row < 1:
        raise ValueError("Choose a positive header row number for a file with headers.")
    if path.suffix.lower() == ".csv":
        return ["CSV"], _read_csv_header(path, source, header_row)
    with _open_excel_worksheet(path, source, sheet) as (sheets, worksheet):
        return sheets, _worksheet_table(worksheet, path, headers_only=True,
                                        allow_unnamed_headers=True, header_row=header_row)


def read_table(path: Path, sheet: str | None = None, *, headers_only: bool = False,
               has_headers: bool = True, allow_unnamed_headers: bool = False,
               allow_single_column: bool = False, header_row: int | None = None) -> Table:
    path = Path(path)
    _validate(path)
    if path.suffix.lower() == ".csv":
        try:
            contents = path.read_text(encoding="utf-8-sig")
        except UnicodeDecodeError:
            contents = path.read_text(encoding="cp1252")
        sample = contents[:65536]
        if header_row is not None and header_row > 1:
            stream = io.StringIO(contents, newline="")
            for _ in islice(stream, header_row - 1):
                pass
            sample = stream.read(65536)
        dialect = _sniff_csv_dialect(sample)
        delimiter = dialect.delimiter
        if has_headers and header_row is None:
            # Preambles with different row widths can defeat Sniffer. Recover
            # the delimiter using a supported header, including later rows.
            candidates = [delimiter, *(value for value in ",;\t|" if value != delimiter)]
            for candidate in candidates:
                probe = csv.reader(io.StringIO(contents, newline=""), dialect, delimiter=candidate,
                                   quotechar='"', doublequote=True)
                if any(_has_supported_header(values) for values in probe):
                    delimiter = candidate
                    break
        # Sniffer can mistake apostrophes inside customer names for quoting and
        # merge hundreds of rows. These exports use standard CSV double quotes;
        # sniff the separator while keeping apostrophes as ordinary text.
        reader = csv.reader(io.StringIO(contents, newline=""), dialect, delimiter=delimiter,
                            quotechar='"', doublequote=True)
        return _table(path, "CSV", reader, has_headers=has_headers, headers_only=headers_only,
                      allow_unnamed_headers=allow_unnamed_headers, allow_single_column=allow_single_column,
                      header_row=header_row)
    if header_row is not None:
        with path.open("rb") as source, _open_excel_worksheet(path, source, sheet) as (_, worksheet):
            return _worksheet_table(worksheet, path, has_headers=has_headers, headers_only=headers_only,
                                    allow_unnamed_headers=allow_unnamed_headers,
                                    allow_single_column=allow_single_column, header_row=header_row)
    with path.open("rb") as source, closing(load_workbook(source, read_only=True, data_only=True)) as book:
        return _read_excel_table(book, path, sheet, has_headers=has_headers, headers_only=headers_only,
                                 allow_unnamed_headers=allow_unnamed_headers, allow_single_column=allow_single_column,
                                 header_row=header_row)


def _read_excel_table(book, path: Path, sheet: str | None, **options) -> Table:
    selected = sheet or book.sheetnames[0]
    if selected not in book.sheetnames:
        raise ValueError(f"Sheet '{selected}' no longer exists in {path.name}.")
    return _worksheet_table(book[selected], path, **options)


def _worksheet_table(worksheet, path: Path, **options) -> Table:
    # Read actual cells even when the dimensions in the export are stale.
    worksheet.reset_dimensions()
    if not options.get("headers_only") and options.get("header_row") is None:
        archive = worksheet.parent._archive
        worksheet_path = worksheet._worksheet_path
        if archive.getinfo(worksheet_path).file_size >= _STYLED_SHEET_MIN_BYTES:
            filtered = _FilteredWorksheet(worksheet.parent, worksheet.title, worksheet_path, worksheet._shared_strings)
            try:
                with closing(filtered.iter_rows(min_row=1, values_only=True)) as rows:
                    return _table(path, worksheet.title, rows, **options)
            except _WorksheetFilterFallback:
                pass
    with closing(worksheet.iter_rows(min_row=1, values_only=True)) as rows:
        return _table(path, worksheet.title, rows, **options)


@contextmanager
def open_table_reader(path: Path):
    """List and inspect sheets through one open archive and shared-string table."""
    _validate(path)
    if path.suffix.lower() == ".csv":
        yield ["CSV"], partial(read_table, path)
    else:
        with path.open("rb") as source, closing(load_workbook(source, read_only=True, data_only=True)) as book:
            yield book.sheetnames, partial(_read_excel_table, book, path)


def normalize(value, options: Options) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        result = str(value)
    elif isinstance(value, (int, float, Decimal)):
        result = format(Decimal(str(value)).normalize(), "f")
    elif isinstance(value, (datetime, date)):
        result = value.isoformat()
    else:
        result = str(value)
    if options.trim_spaces:
        result = result.strip()
    return result.casefold() if options.ignore_case else result


def suggest_mappings(file_headers: list[str], database_headers: list[str],
                     file_key: str, database_key: str) -> list[ColumnMapping]:
    """Direct header matches and explicit HSBC export aliases; never infer by position."""
    database_names = {name.casefold(): name for name in database_headers}
    if is_mbtc_woff_email_pair(file_headers, database_headers):
        fields = {"email": ("emails", "Text"), "ob": ("ob", "Currency"),
                  "max_disc": ("max discount", "Currency")}
        mappings = [ColumnMapping(file_key, database_key)]
        for name in file_headers:
            field = fields.get(name.casefold())
            if field and name != file_key:
                expected, comparison = field
                mappings.append(ColumnMapping(name, database_names[expected], comparison))
        return mappings
    if is_maya_email_pair(file_headers, database_headers):
        fields = {"name": database_names["name"], "email": database_names["email_address"]}
        return [ColumnMapping(name, database_key if name == file_key else fields[name.casefold()])
                for name in file_headers if name == file_key or name.casefold() in fields]
    if is_cimb_database(database_headers) and is_cimb_email_blast(file_headers):
        fields = {"primary_key": ("LOAN ACCOUNT NO.", "Text"), "email": ("EMAIL ADDRESS", "Text"),
                  "name": ("CUST_NAME", "Text"), "product": ("PLACEMENT", "Product")}
        return [ColumnMapping(name, database_names[fields[name.casefold()][0].casefold()], fields[name.casefold()][1])
                for name in file_headers if name.casefold() in fields]
    if is_bpi_xdays_email_pair(file_headers, database_headers):
        fields = {"lan": ("account number", "Text"), "name": ("customer name", "Text"),
                  "email": ("email address", "Text"), "ob": ("past due amount", "Number"),
                  "ob_format": ("past due amount", "Number")}
        return [ColumnMapping(name, database_key) if name == file_key else
                ColumnMapping(name, database_names[fields[name.casefold()][0]], fields[name.casefold()][1])
                for name in file_headers if name == file_key or name.casefold() in fields]
    if (is_hsbc_sms_discount_blast(file_headers)
            and is_hsbc_mobile_pair(file_headers, database_headers, file_key, database_key)):
        # Offers and unnamed helpers are deliberately excluded, even if their
        # values happen to agree with another database field.
        fields = {"chcode": (database_key, "Text"), "chname": ("Name", "Text"),
                  "lastname": ("Last Name", "Text"), "producttype": ("PROD TYPE", "Product"),
                  "mobile": ("Mobile phone", "Phone"), "formatted mobile": ("Mobile phone", "Phone")}
        return [ColumnMapping(name, database_names[fields[name.casefold()][0].casefold()],
                              fields[name.casefold()][1])
                for name in file_headers if name.casefold() in fields]
    if is_salad_ml_database(database_headers) and database_key.casefold() == "uid code/old ic":
        fields = {"primary_key": database_key, "indexone_uid": database_key,
                  "email": "caseCustomerEmail", "chname": "caseCustomerName",
                  "accountnumber": "caseAccountNo", "financingnumber": "caseBaseAccountNo"}
        return [ColumnMapping(name, database_names[fields[name.casefold()].casefold()])
                for name in file_headers if name.casefold() in fields]
    if is_datagrid_balance_viber_pair(file_headers, database_headers, file_key, database_key):
        fields = balance_viber_database_fields(database_headers)
        return [ColumnMapping(name, database_names[fields[name.casefold()][0].casefold()],
                              fields[name.casefold()][1])
                for name in file_headers if name.casefold() in fields]
    if is_salad_endo_pair(file_headers, database_headers, file_key, database_key):
        # Campaign agent assignments and blank legacy IDs are not account keys.
        fields = {"accountnumber": "caseAccountNo", "chname": "caseCustomerName", "email": "caseCustomerEmail"}
        return [ColumnMapping(name, database_names[fields[name.casefold()].casefold()])
                for name in file_headers if name.casefold() in fields]
    if is_datagrid_pl_viber_pair(file_headers, database_headers, file_key, database_key):
        # PL campaign columns contain staff names/codes and template values.
        # Only these three fields have established database counterparts.
        fields = {"debtorid": ("Debtor ID", "Text"), "fullname": ("Name", "Text"),
                  "phone": ("Last Called No.", "Phone")}
        return [ColumnMapping(name, database_names[fields[name.casefold()][0].casefold()],
                              fields[name.casefold()][1])
                for name in file_headers if name.casefold() in fields]
    aliases = {
        "email": ("Email address", "Text"),
        "primary_key": (database_key, "Text"),
        "indexone_uid": (database_key, "Text"),
        "chname": ("Name", "Text"),
        "chname_format": ("Last Name", "Text"),
        "lastname": ("Last Name", "Text"),
        "formatted mobile": ("Mobile phone", "Phone"),
        "product_type": ("PROD TYPE", "Product"),
        "producttype": ("PROD TYPE", "Product"),
        "ob_at_endorsement": ("OB", "Number"),
    }
    datagrid_aliases = {}
    if is_datagrid_viber_pair(file_headers, database_headers, file_key, database_key):
        datagrid_aliases["fullname"] = ("Name", "Text")
    if is_datagrid_pair(file_headers, database_headers, file_key, database_key):
        datagrid_aliases = {
            "indexone_uid": (database_key, "Text"),
            "primary_key": (database_key, "Text"),
            "chname": ("Name", "Text"),
            "email": ("Email", "Text"),
            "accountnumber": ("Account No.", "Text"),
        }
        if is_cbs_apd_email_blast(file_headers) and "account type" in database_names:
            datagrid_aliases["campaignbucket"] = ("Account Type", "Text")
        if "financing/card no." in database_names:
            datagrid_aliases["financingnumber"] = ("Financing/Card No.", "Text")
        if is_datagrid_salad_email_blast(file_headers):
            # These assignments have explicit counterparts in this export.
            # Payment offers and criteria are campaign rules, not balances.
            for field, expected, comparison in (
                ("agentcode", "AgentCode", "Text"),
                ("agentname", "AgentName", "Text"),
                ("ob", "OB", "Number"),
            ):
                if expected.casefold() in database_names:
                    datagrid_aliases[field] = (expected, comparison)
    mappings = []
    for name in file_headers:
        if name == file_key:
            comparison = "Phone" if phone_column([name]) and phone_column([database_key]) else "Text"
            mappings.append(ColumnMapping(name, database_key, comparison))
        elif phone_column([name]):
            expected = database_names.get(name.casefold()) or phone_column(database_headers)
            if expected:
                mappings.append(ColumnMapping(name, expected, "Phone"))
        elif name.casefold() in datagrid_aliases:
            expected, comparison = datagrid_aliases[name.casefold()]
            mappings.append(ColumnMapping(name, database_names[expected.casefold()], comparison))
        elif name.casefold() in database_names:
            mappings.append(ColumnMapping(name, database_names[name.casefold()]))
        elif name.casefold() in aliases:
            expected, comparison = aliases[name.casefold()]
            if expected.casefold() in database_names:
                mappings.append(ColumnMapping(name, database_names[expected.casefold()], comparison))
    return mappings


def suggest_manual_mappings(file_headers: list[str], database_headers: list[str],
                            file_key: str, database_key: str) -> list[ColumnMapping]:
    """Use established field mappings while keeping the selected lookup fixed."""
    suggestions = suggest_mappings(file_headers, database_headers, file_key, database_key)
    excluded = {file_key.casefold(), "flow_stage"}
    if (file_key.casefold() == "email" and database_key.casefold() == "email address"
            and is_cimb_database(database_headers) and is_cimb_email_blast(file_headers)):
        excluded.add("primary_key")
    return [ColumnMapping(file_key, database_key),
            *(item for item in suggestions if item.file_column.casefold() not in excluded
              and item.database_column != database_key
              and not item.file_column.casefold().startswith("unnamed column "))]


def _field_mappings(target: Table, table: Table, source: Source, database_key: str,
                    options: Options) -> list[ColumnMapping]:
    if source.mappings is not None:
        return list(source.mappings)
    if not source.has_headers:
        return [ColumnMapping(source.column, database_key)]
    suggest = suggest_manual_mappings if options.manual else suggest_mappings
    return suggest(target.headers, table.headers, source.column, database_key)


def is_customer_name_column(header: str) -> bool:
    name = re.sub(r"\s+\[\d+\]$", "", header.strip())
    return re.sub(r"[^a-z0-9]", "", name.casefold()) in CUSTOMER_NAME_ALIASES


def compare_value(value, comparison: str, options: Options, *, customer_name: bool = False,
                  ignore_name_title: bool = False) -> str:
    if comparison == "Text" and customer_name and isinstance(value, str):
        value = value.replace("?", "")
        if ignore_name_title:
            value = HSBC_LAST_NAME_TITLE.sub("", value.strip() if options.trim_spaces else value, count=1)
    if comparison == "Phone":
        text = normalize(value, options)
        if re.fullmatch(r"[+0-9()\s-]+", text):
            compact = re.sub(r"[()\s-]", "", text)
            mobile = re.fullmatch(r"(?:\+?63|0)?(9[0-9]{9})", compact)
            if mobile:
                return "+63" + mobile.group(1)
        return text
    if comparison in {"Number", "Currency"} and value is not None and str(value).strip():
        try:
            number = Decimal(str(value).strip().replace(",", ""))
            if number.is_finite():
                if comparison == "Currency":
                    amount = number.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    return format(abs(amount) if not amount else amount, ".2f")
                return format(number, "f").rstrip("0").rstrip(".") if "." in format(number, "f") else format(number, "f")
        except InvalidOperation:
            pass
    if comparison == "Product":
        product = str(value or "").strip().casefold()
        family = {"credit card": "cards", "cards": "cards", "personal loan": "loan", "loan": "loan",
                  "ploan co": "loan", "ploan pco": "loan", "lazpay": "lazpay",
                  "lazpay co": "lazpay", "lazpay pco": "lazpay"}
        if product in family:
            return family[product]
    return normalize(value, options)


def _name_text_matches(actual: str, expected: str) -> bool:
    """Compare normalized names, allowing a lost enye only at the same position.

    U+FFFD is already present in some exports, so decoding cannot recover its
    original letter. Never treat it as a wildcard for any other character.
    """
    if actual == expected:
        return True
    return len(actual) == len(expected) and all(
        left == right
        or (left == "\ufffd" and right in "\u00d1\u00f1")
        or (right == "\ufffd" and left in "\u00d1\u00f1")
        for left, right in zip(actual, expected)
    )


def _signature_difference_count(actual: tuple, expected: tuple, name_positions: set[int]) -> int:
    return sum(
        not (_name_text_matches(left, right) if index in name_positions else left == right)
        for index, (left, right) in enumerate(zip(actual, expected))
    )


def find_header(headers: Iterable[str], name: str) -> str:
    return next((header for header in headers if header.casefold() == name.strip().casefold()), "")


def _identify_flow_stage(target: Table, result: FileResult) -> None:
    result.flow_stage_column = find_header(target.headers, "FLOW_STAGE")
    if not result.flow_stage_column:
        raise ValueError("The uploaded file must have a FLOW_STAGE header to identify the file type.")
    position = target.headers.index(result.flow_stage_column)
    stages = {}
    blank_rows = []
    for number, values in target.rows:
        value = "" if values[position] is None else str(values[position]).strip()
        if not value:
            blank_rows.append(number)
        else:
            stages.setdefault(value.casefold(), value.upper())
    if blank_rows:
        raise ValueError(f"FLOW_STAGE is blank at source row(s) {', '.join(map(str, blank_rows[:20]))}. Every row needs the file identifier.")
    if len(stages) > 1:
        raise ValueError(f"The file contains multiple FLOW_STAGE identifiers ({', '.join(stages.values())}). Upload a separate file for each stage.")
    if not stages:
        raise ValueError("The file has no data rows with a FLOW_STAGE identifier.")
    result.flow_stage = next(iter(stages.values()))


def _compare_mapped(table: Table, target: Table, database: Source, source: Source,
                    result: FileResult, options: Options, lookup: dict, database_rows: dict[int, tuple],
                    cancelled: Callable[[], bool]) -> None:
    result.comparison_mode = "Uploaded rows"
    mappings = _field_mappings(target, table, source, database.column, options)
    if (source.mappings is None and source.has_headers
            and is_datagrid_pair(target.headers, table.headers, source.column, database.column)):
        # Some email exports leave their unused legacy identifier empty.
        # The lookup key and partially populated identifiers remain checked.
        for item in mappings:
            if item.file_column != source.column and item.file_column.casefold() in CHCODE_ALIASES[1:]:
                position = target.headers.index(item.file_column)
                if target.rows and all(values[position] is None or not str(values[position]).strip()
                                       for _, values in target.rows):
                    result.unchecked_reasons[item.file_column] = (
                        f"Optional identifier is blank in every row; {source.column} identifies the {database.column} record")
        mappings = [item for item in mappings if item.file_column not in result.unchecked_reasons]
    if result.flow_stage_required:
        if source.mappings is not None and any(item.file_column == result.flow_stage_column for item in mappings):
            raise ValueError("FLOW_STAGE is the file identifier and must not be mapped to a database column.")
        mappings = [item for item in mappings if item.file_column != result.flow_stage_column]
    if not any(item.file_column == source.column and item.database_column == database.column for item in mappings):
        raise ValueError(f"The {source.column}-to-{database.column} mapping is required.")
    if len({item.file_column for item in mappings}) != len(mappings):
        raise ValueError("Each file column can have only one database mapping.")
    for item in mappings:
        if item.file_column not in target.headers or item.database_column not in table.headers:
            raise ValueError(f"Mapping no longer exists: {item.file_column} → {item.database_column}. Review field mappings.")
        if item.comparison not in {"Text", "Number", "Product", "Phone", "Currency"}:
            raise ValueError(f"Unknown comparison type: {item.comparison}")
    result.mappings = mappings
    result.ignored_columns = [name for name in target.headers if name not in {item.file_column for item in mappings}
                              and name != result.flow_stage_column]
    profile_headers = [] if options.manual and source.mappings is not None else target.headers
    cimb_lookup = (source.column.casefold(), database.column.casefold())
    cimb = (is_cimb_database(table.headers) and is_cimb_email_blast(profile_headers)
            and (not options.manual or cimb_lookup in {("primary_key", "loan account no."), ("email", "email address")}))
    cimb_key_position = target.headers.index(find_header(target.headers, "primary_key")) if cimb else None
    cimb_email_check = (cimb and source.column.casefold() == "email" and database.column.casefold() == "email address"
                        and not any(item.file_column.casefold() == "primary_key" for item in mappings))
    if cimb:
        scientific_count = sum(is_scientific_identifier(values[cimb_key_position]) for _, values in target.rows)
        if cimb_email_check:
            result.validation_notes.append(
                "CIMB email check: a row matches when email, customer name and product agree on the same database record. "
                "Account numbers are NOT CHECKED and do not affect this result.")
            shared_emails = sum(len(lookup.get(normalize(values[target.headers.index(source.column)], options), [])) > 1
                                for _, values in target.rows)
            if shared_emails:
                result.validation_notes.append(
                    f"{shared_emails:,} rows use an email shared by multiple database records. "
                    "Matching checks verify contact fields; no unique loan account is assigned.")
            if scientific_count:
                result.validation_notes.append(
                    f"{scientific_count:,} account keys use scientific notation. Original account values are retained; "
                    "rounded account digits are not reconstructed.")
        elif scientific_count:
            result.validation_notes.append(
                f"{scientific_count:,} primary_key values use scientific notation. Email finds candidate records only; "
                "rounded account digits cannot be recovered. A full loan account number is required to pass.")
        result.validation_notes.append(
            "CIMB product comparison: "
            "PERSONAL LOAN = PLOAN CO / PLOAN PCO; LAZPAY = LAZPAY CO / LAZPAY PCO.")
        for name in result.ignored_columns:
            result.unchecked_reasons[name] = ("Account number is NOT CHECKED in this automatic email check; email, name and product establish the result"
                                               if name.casefold() == "primary_key" and cimb_email_check else
                                               "No confirmed CIMB masterfile mapping; not used to establish customer identity"
                                               if name.casefold() == "indexone_uid" else
                                               "No confirmed CIMB masterfile mapping")
    if is_hsbc_sms_discount_blast(profile_headers):
        for name in result.ignored_columns:
            if name.casefold() == "discount":
                result.unchecked_reasons[name] = "Discount offer; no confirmed database field or approved calculation rule"
            elif name.casefold().startswith("unnamed column "):
                result.unchecked_reasons[name] = "Unnamed source column; no confirmed database mapping; original loaded value retained"
    if is_mbtc_woff_email_pair(profile_headers, table.headers):
        result.validation_notes.append(
            "MBTC write-off email check: account, email, outstanding balance and maximum discount "
            "must agree on one database row. Amounts are rounded half-up to two decimal places.")
        for name in result.ignored_columns:
            result.unchecked_reasons[name] = "No confirmed MBTC write-off database mapping"
    if is_bpi_xdays_email_pair(profile_headers, table.headers):
        reasons = {
            "classification": "Campaign segment label; database CLASSIFICATION stores the account classification",
            "duedate": "Campaign date; database DUE DATE stores a numeric day",
            "discount_amount": "Campaign offer without a confirmed database field or calculation rule",
            "masked": "Masked display value; lan is used for account lookup",
            "primary_key": "Campaign identifier without a confirmed database counterpart; lan is used for account lookup",
        }
        for name in result.ignored_columns:
            if name.casefold() in reasons:
                result.unchecked_reasons[name] = reasons[name.casefold()]
    if is_datagrid_balance_viber_blast(profile_headers):
        for name in result.ignored_columns:
            if name.casefold() in {"monthly", "terms", "promo"}:
                result.unchecked_reasons[name] = "Campaign offer; no confirmed database mapping or calculation rule"
            elif name.casefold() in {"firstname", "lastname", "chcode"}:
                result.unchecked_reasons[name] = "Staff assignment or template field; customer name is checked using FullName"
            elif name.casefold() == "level":
                result.unchecked_reasons[name] = "Campaign level; no confirmed database mapping or calculation rule in this DataGrid export"
    if is_datagrid_pair(profile_headers, table.headers, source.column, database.column) and is_datagrid_salad_email_blast(profile_headers):
        for name in result.ignored_columns:
            if name.casefold() in {"criteria", "monthly1", "monthly2", "monthly3", "amount1", "amount2", "amount3"}:
                result.unchecked_reasons[name] = "Campaign criteria or payment offer; no confirmed database mapping"
    if not target.rows:
        raise ValueError("The selected file has column headers but no data rows to validate.")
    positions = [(target.headers.index(item.file_column), table.headers.index(item.database_column), item) for item in mappings]
    customer_name_fields = {item.file_column for item in mappings
                            if is_customer_name_column(item.database_column)
                            or (not source.database_column and is_customer_name_column(item.file_column))}
    last_name_fields = ({item.file_column for item in mappings if item.comparison == "Text"
                         and re.sub(r"[^a-z0-9]", "", item.database_column.casefold()) == "lastname"
                         and item.file_column != source.column}
                        if is_hsbc_mobile_pair(profile_headers, table.headers, source.column, database.column) else set())
    name_positions = {index for index, (_, _, item) in enumerate(positions)
                      if item.comparison == "Text" and item.file_column in customer_name_fields
                      and item.file_column != source.column}
    maya_name_mapping = None
    if is_maya_email_pair(profile_headers, table.headers):
        maya_name_mapping = next((item for item in mappings if item.file_column != source.column
                                  and _is_maya_campaign_name(item)), None)
        if maya_name_mapping is not None:
            maya_surname_position = table.headers.index(find_header(table.headers, "LAST_NAME"))

    def database_value(row, position, mapping):
        value = row[position]
        if mapping is not maya_name_mapping:
            return value
        name = str(value or "").strip()
        surname = str(row[maya_surname_position] or "").strip()
        if name and surname:
            return f"{name[0]} {surname}"
        return None

    # An uploaded row is validated independently; database rows may be reused by
    # repeated uploaded CHCODEs and by separate campaign files.
    key_position = target.headers.index(source.column)
    key_mapping = next(item for item in mappings if item.file_column == source.column
                       and item.database_column == database.column)
    required_phone = (phone_column(profile_headers) if (
        options.allow_missing_flow_stage and source.has_headers and not find_header(target.headers, "FLOW_STAGE")
        or is_datagrid_pl_viber_pair(profile_headers, table.headers, source.column, database.column)
        or is_hsbc_sms_discount_blast(profile_headers)) else "")
    if source.database_column and required_phone and all(item.file_column != required_phone for item in mappings):
        required_phone = ""
    phone_position = target.headers.index(required_phone) if required_phone else None
    database_key_position = table.headers.index(database.column)
    data_positions = [index for index, (file_pos, db_pos, _) in enumerate(positions)
                      if file_pos != key_position and db_pos != database_key_position]
    result.match_any_field = source.match_any_field and bool(data_positions)
    if result.match_any_field:
        result.validation_notes.append("A row matches when at least one populated mapped field agrees on the same account. Other differences are listed in the file details and Excel report.")
    database_signatures = {}
    exact = {}
    indexed_keys = set()
    for row_number, values in target.rows:
        if cancelled():
            raise Cancelled()
        key = compare_value(values[key_position], key_mapping.comparison, options,
                            customer_name=key_mapping.file_column in customer_name_fields)
        if key in lookup and key not in indexed_keys:
            for number in lookup[key]:
                if cancelled():
                    raise Cancelled()
                expected = database_rows[number]
                database_signature = tuple(compare_value(database_value(expected, db_pos, item), item.comparison, options,
                                                          customer_name=item.file_column in customer_name_fields,
                                                          ignore_name_title=item.file_column in last_name_fields)
                                           for _, db_pos, item in positions)
                database_signatures[number] = database_signature
                exact.setdefault((key, database_signature), number)
            indexed_keys.add(key)
        signature = tuple(compare_value(values[file_pos], item.comparison, options,
                                         customer_name=item.file_column in customer_name_fields,
                                         ignore_name_title=item.file_column in last_name_fields)
                          for file_pos, _, item in positions)
        matched = exact.get((key, signature))
        blank_phone = phone_position is not None and not normalize(values[phone_position], options)
        if matched is None and not blank_phone and key in lookup:
            # Only compare names within the same identifier's database rows.
            matched = next((number for number in lookup[key] if not _signature_difference_count(
                signature, database_signatures[number], name_positions)), None)
        if blank_phone and not result.match_any_field:
            matched = None
        invalid_cimb_key = cimb and not cimb_email_check and is_scientific_identifier(values[cimb_key_position])
        if invalid_cimb_key:
            matched = None
        partial_match = False
        if result.match_any_field and key in lookup and not invalid_cimb_key:
            populated = [(index, signature[index]) for index in data_positions if signature[index]]
            if populated and (matched is None or blank_phone):
                candidates = []
                for number in lookup[key]:
                    expected = database_signatures[number]
                    agreements = sum(_name_text_matches(value, expected[index]) if index in name_positions
                                     else value == expected[index] for index, value in populated)
                    candidates.append((agreements, number))
                agreements, candidate = max(candidates, key=lambda item: item[0])
                if agreements:
                    matched = candidate
                    partial_match = True
            elif not populated:
                matched = None
        if not key:
            status = "BLANK KEY"
        elif key not in lookup:
            status = "NOT FOUND"
        elif matched is not None:
            status = "MATCHED"
        else:
            status = "DIFFERENT"
            # Show the candidate with the fewest differing mapped values.
            matched = min(lookup[key], key=lambda number: _signature_difference_count(
                signature, database_signatures[number], name_positions))
        if status == "DIFFERENT" or partial_match:
            expected = database_rows[matched]
            for file_pos, db_pos, item in positions:
                actual, wanted = values[file_pos], database_value(expected, db_pos, item)
                name_field = item.file_column in customer_name_fields
                actual_text = compare_value(actual, item.comparison, options, customer_name=name_field,
                                            ignore_name_title=item.file_column in last_name_fields)
                wanted_text = compare_value(wanted, item.comparison, options, customer_name=name_field,
                                            ignore_name_title=item.file_column in last_name_fields)
                name_match = (item.comparison == "Text" and name_field and item.file_column != source.column)
                if not (_name_text_matches(actual_text, wanted_text) if name_match else actual_text == wanted_text):
                    label = item.file_column if item.file_column == item.database_column else f"{item.file_column} → {item.database_column}"
                    result.differences.append((row_number, matched, label, actual, wanted))
                elif blank_phone and item.file_column == required_phone:
                    label = item.file_column if item.file_column == item.database_column else f"{item.file_column} → {item.database_column}"
                    result.differences.append((row_number, matched, label, actual, "(phone number required)"))
                elif invalid_cimb_key and file_pos == cimb_key_position:
                    result.differences.append((row_number, matched, item.file_column, actual,
                                               "(full loan account number required; scientific notation cannot verify identity)"))
        result.records.append((row_number, status, str(matched) if matched is not None else "", values))
        if matched is not None and not invalid_cimb_key:
            result.lookup_matches.append(LookupMatch(
                row_number, matched, values[key_position], database_rows[matched][database_key_position],
                status, database.column))


def check_files(database: Source, files: list[Source], options: Options,
                progress: Callable[[int, int, FileResult], None] | None = None,
                cancelled: Callable[[], bool] = lambda: False, *,
                database_table: Table | None = None) -> list[FileResult]:
    if not database.has_headers:
        raise ValueError("The database must have a header row containing CHCODE or the supported DataGrid fields.")
    table = database_table if database_table is not None else read_table(
        database.path, database.sheet, allow_unnamed_headers=database.allow_unnamed_headers,
        header_row=database.header_row)
    if database.column not in table.headers:
        raise ValueError(f"Database column '{database.column}' no longer exists.")
    comparison_headers = [name for name in table.headers if not (options.require_flow_stage and name.casefold() == "flow_stage")]
    customer_name_columns = {name for name in comparison_headers if is_customer_name_column(name)}
    comparison_positions = [table.headers.index(name) for name in comparison_headers]
    position = table.headers.index(database.column)
    lookup: dict[str, list[int]] = {}
    database_rows = dict(table.rows)
    signatures = {}
    for row_number, values in table.rows:
        if cancelled():
            raise Cancelled()
        key = compare_value(values[position], "Text", options, customer_name=database.column in customer_name_columns)
        if key:
            lookup.setdefault(key, []).append(row_number)
            if not options.mapped_fields:
                signatures[row_number] = tuple(compare_value(values[index], "Text", options,
                                                              customer_name=table.headers[index] in customer_name_columns)
                                               for index in comparison_positions)
    if not lookup:
        raise ValueError("The database match column has no nonblank values.")
    results = []
    viber_lookups = {}
    pl_viber_lookup = None
    inferred_lookups = {(database.column, "Text"): lookup} if options.manual else {}
    skipped_by_lookup = {}
    for index, source in enumerate(files, 1):
        if cancelled():
            raise Cancelled()
        result = FileResult(source, [], [], database_headers=table.headers,
                            comparison_mode="Uploaded rows" if options.mapped_fields else "Full database copy",
                            flow_stage_required=options.require_flow_stage and source.has_headers,
                            database_match_column=database.column)
        try:
            if source.detection_error:
                raise ValueError(source.detection_error)
            if not source.has_headers and not options.mapped_fields:
                raise ValueError("Headerless files support uploaded-row checks only. Choose Validate uploaded rows.")
            target = read_table(source.path, source.sheet, has_headers=source.has_headers,
                                allow_unnamed_headers=source.allow_unnamed_headers,
                                allow_single_column=not source.has_headers and source.column == "Column A",
                                header_row=source.header_row)
            result.headers = target.headers
            if source.column not in target.headers:
                raise ValueError(f"Match column '{source.column}' no longer exists.")
            comparison_database, comparison_lookup = database, lookup
            cimb_master_fields = _header_names(table.headers) & {"loan account no.", "cust_name", "placement"}
            if (options.mapped_fields and not options.manual
                    and is_cimb_email_blast(target.headers) and len(cimb_master_fields) >= 2
                    and not is_cimb_database(table.headers)):
                raise ValueError("CIMB email checks require LOAN ACCOUNT NO., EMAIL ADDRESS, CUST_NAME and PLACEMENT in the database.")
            if (options.mapped_fields and not source.database_column
                    and is_hsbc_sms_discount_blast(target.headers)
                    and not is_hsbc_mobile_pair(target.headers, table.headers, source.column, database.column)):
                raise ValueError("HSBC SMS discount checks require CHCODE, Mobile phone, Name, Last Name and PROD TYPE in the database, using CHCODE for lookup.")
            if source.database_column:
                if not options.mapped_fields:
                    raise ValueError("Per-file database lookup columns support uploaded-row checks only.")
                if source.database_column not in table.headers:
                    raise ValueError(f"Database column '{source.database_column}' no longer exists.")
                mappings = _field_mappings(target, table, source, source.database_column, options)
                key_mappings = [item for item in mappings if item.file_column == source.column]
                if len(key_mappings) != 1 or key_mappings[0].database_column != source.database_column:
                    raise ValueError(f"The {source.column}-to-{source.database_column} mapping is required.")
                key_mapping = key_mappings[0]
                if key_mapping.comparison not in {"Text", "Number", "Product", "Phone", "Currency"}:
                    raise ValueError(f"Unknown comparison type: {key_mapping.comparison}")
                comparison_database = replace(database, column=source.database_column)
                result.database_match_column = source.database_column
                cache_key = (source.database_column, key_mapping.comparison)
                if cache_key not in inferred_lookups:
                    candidate_lookup = {}
                    key_position = table.headers.index(source.database_column)
                    for number, values in table.rows:
                        if cancelled():
                            raise Cancelled()
                        key = compare_value(values[key_position], key_mapping.comparison, options,
                                            customer_name=is_customer_name_column(source.database_column))
                        if key:
                            candidate_lookup.setdefault(key, []).append(number)
                    if not candidate_lookup:
                        raise ValueError(f"The database {source.database_column} column has no nonblank values.")
                    inferred_lookups[cache_key] = candidate_lookup
                comparison_lookup = inferred_lookups[cache_key]
            if (options.mapped_fields and not source.database_column and source.has_headers and is_salad_endo_database(table.headers)
                    and not _has_chcode(table.headers) and not _has_chcode(target.headers)
                    and not is_salad_endo_pair(target.headers, table.headers, source.column, database.column)):
                raise ValueError("SBF endorsement email checks require accountnumber, chname, and email, using accountnumber to match caseAccountNo.")
            if (options.mapped_fields and not source.database_column and is_datagrid_pl_viber_blast(target.headers)
                    and source.column.casefold() == "debtorid"):
                if not is_datagrid_pl_viber_pair(target.headers, table.headers, source.column, database.column):
                    raise ValueError("PL Viber checks require a DataGrid database with Name, Old I.C., Account No., Email, Last Called No., and Debtor ID columns, using Old I.C. or Debtor ID as its database key.")
                debtor_column = find_header(table.headers, "Debtor ID")
                comparison_database = replace(database, column=debtor_column)
                result.database_match_column = debtor_column
                if pl_viber_lookup is None:
                    candidate_lookup = {}
                    debtor_position = table.headers.index(debtor_column)
                    for number, values in table.rows:
                        if cancelled():
                            raise Cancelled()
                        debtor = normalize(values[debtor_position], options)
                        if debtor:
                            candidate_lookup.setdefault(debtor, []).append(number)
                    if not candidate_lookup:
                        raise ValueError("The database Debtor ID column has no nonblank values.")
                    pl_viber_lookup = candidate_lookup
                comparison_lookup = pl_viber_lookup
            if (options.mapped_fields and not source.database_column
                    and (is_datagrid_viber_blast(target.headers) or is_datagrid_balance_viber_blast(target.headers))
                    and source.column.casefold() == "phone"):
                balance_viber = is_datagrid_balance_viber_blast(target.headers)
                if balance_viber and not is_datagrid_balance_viber_pair(target.headers, table.headers, source.column, database.column):
                    raise ValueError("Balance Viber checks require a DataGrid database with Name, Old I.C., Account No. and either Phone, OB, Level or Email, Last Called No., Balance. The database key must be Old I.C. or the profile's phone column.")
                if not balance_viber and not is_datagrid_viber_pair(target.headers, table.headers, source.column, database.column):
                    raise ValueError("SALAD Viber checks require a DataGrid database with Name, Old I.C., Account No., Email, and Last Called No. columns, using Old I.C. or Last Called No. as its database key.")
                fields = balance_viber_database_fields(table.headers) if balance_viber else {}
                database_phone = find_header(table.headers, fields["phone"][0] if balance_viber else "Last Called No.")
                comparison_database = replace(database, column=database_phone)
                result.database_match_column = database_phone
                if database_phone not in viber_lookups:
                    viber_lookup = {}
                    phone_position = table.headers.index(database_phone)
                    for number, values in table.rows:
                        if cancelled():
                            raise Cancelled()
                        phone = compare_value(values[phone_position], "Phone", options)
                        if phone:
                            viber_lookup.setdefault(phone, []).append(number)
                    viber_lookups[database_phone] = viber_lookup
                if not viber_lookups[database_phone]:
                    raise ValueError(f"The database {database_phone} column has no nonblank phone numbers.")
                comparison_lookup = viber_lookups[database_phone]
            # Exclusions follow the actual lookup for this file. A row with a
            # blank Old I.C. may still be valid for a phone or Debtor ID lookup.
            lookup_id = id(comparison_lookup)
            if lookup_id not in skipped_by_lookup:
                included_rows = {number for numbers in comparison_lookup.values() for number in numbers}
                skipped_by_lookup[lookup_id] = [number for number, _ in table.rows if number not in included_rows]
            result.skipped_database_rows = skipped_by_lookup[lookup_id].copy()
            if (options.mapped_fields and options.allow_missing_flow_stage and source.has_headers
                    and not find_header(target.headers, "FLOW_STAGE") and phone_column(target.headers)
                    and not phone_column(table.headers)
                    and not (source.database_column and source.mappings is not None)):
                raise ValueError("The file has no FLOW_STAGE and contains phone numbers, but the database has no supported phone column.")
            if (options.mapped_fields and result.flow_stage_required
                    and not find_header(target.headers, "FLOW_STAGE")
                    and (options.allow_missing_flow_stage or is_filename_identified_pair(
                        target.headers, table.headers, source.column, database.column))):
                result.flow_stage_required = False
            if result.flow_stage_required:
                _identify_flow_stage(target, result)
            if options.mapped_fields:
                _compare_mapped(table, target, comparison_database, source, result, options, comparison_lookup,
                                database_rows, cancelled)
                results.append(result)
                if progress:
                    progress(index, len(files), result)
                continue
            target_position = target.headers.index(source.column)
            target_columns = {name.casefold(): i for i, name in enumerate(target.headers) if name != result.flow_stage_column}
            database_columns = {name.casefold(): i for i, name in enumerate(table.headers)}
            result.missing_columns = [name for name in comparison_headers if name.casefold() not in target_columns]
            result.extra_columns = [name for name in target.headers if name.casefold() not in database_columns and name != result.flow_stage_column]
            schema_matches = not result.missing_columns and not result.extra_columns
            # Reserve identical rows before pairing modified rows with the same CHCODE.
            # This keeps duplicate CHCODEs independent of source row order.
            available = defaultdict(deque)
            for number, signature in signatures.items():
                if cancelled():
                    raise Cancelled()
                available[signature].append(number)
            consumed = set()
            exact = {}
            if schema_matches:
                for number, values in target.rows:
                    if cancelled():
                        raise Cancelled()
                    signature = tuple(compare_value(values[target_columns[name.casefold()]], "Text", options,
                                                      customer_name=name in customer_name_columns)
                                      for name in comparison_headers)
                    candidates = available.get(signature)
                    if candidates:
                        matched = candidates.popleft()
                        exact[number] = matched
                        consumed.add(matched)
                # Reserve compatible damaged-name rows after exact rows, before
                # pairing changed rows. Duplicate accounts still consume one row.
                name_positions = {index for index, name in enumerate(comparison_headers)
                                  if name in customer_name_columns and name != database.column}
                for number, values in target.rows:
                    if cancelled():
                        raise Cancelled()
                    if number in exact:
                        continue
                    key = compare_value(values[target_position], "Text", options,
                                        customer_name=database.column in customer_name_columns)
                    signature = tuple(compare_value(values[target_columns[name.casefold()]], "Text", options,
                                                      customer_name=name in customer_name_columns)
                                      for name in comparison_headers)
                    matched = next((candidate for candidate in lookup.get(key, [])
                                    if candidate not in consumed and not _signature_difference_count(
                                        signature, signatures[candidate], name_positions)), None)
                    if matched is not None:
                        exact[number] = matched
                        consumed.add(matched)
            remaining = {key: deque(number for number in numbers if number not in consumed)
                         for key, numbers in lookup.items()}
            for row_number, values in target.rows:
                if cancelled():
                    raise Cancelled()
                key = compare_value(values[target_position], "Text", options,
                                    customer_name=database.column in customer_name_columns)
                matched = exact.get(row_number)
                if matched is not None:
                    status = "MATCHED"
                elif not key:
                    status = "BLANK KEY"
                elif key not in lookup:
                    status = "NOT FOUND"
                elif remaining[key]:
                    matched = remaining[key].popleft()
                    consumed.add(matched)
                    status = "DIFFERENT"
                    expected = database_rows[matched]
                    for name in comparison_headers:
                        name_key = name.casefold()
                        expected_value = expected[database_columns[name_key]]
                        if name_key not in target_columns:
                            result.differences.append((row_number, matched, name, "(missing column)", expected_value))
                        else:
                            actual = values[target_columns[name_key]]
                            name_field = name in customer_name_columns
                            actual_text = compare_value(actual, "Text", options, customer_name=name_field)
                            wanted_text = compare_value(expected_value, "Text", options, customer_name=name_field)
                            name_match = name_field and name != database.column
                            if not (_name_text_matches(actual_text, wanted_text) if name_match else actual_text == wanted_text):
                                result.differences.append((row_number, matched, name, actual, expected_value))
                    for name in result.extra_columns:
                        result.differences.append((row_number, matched, name, values[target_columns[name.casefold()]], "(no database column)"))
                else:
                    status = "EXTRA ROW"
                result.records.append((row_number, status, str(matched) if matched is not None else "", values))
                if matched is not None:
                    expected_key = database_rows[matched][position]
                    if key == compare_value(expected_key, "Text", options,
                                            customer_name=database.column in customer_name_columns):
                        result.lookup_matches.append(LookupMatch(
                            row_number, matched, values[target_position], expected_key, status, database.column))
            result.missing_rows = [(number, values) for number, values in table.rows
                                   if number in included_rows and number not in consumed]
        except Cancelled:
            raise
        except Exception as error:
            result.error = str(error)
        results.append(result)
        if progress:
            progress(index, len(files), result)
    return results


def export_report(path: Path | BinaryIO, database: Source, options: Options, results: list[FileResult],
                  *, databases: tuple[Source, ...] = (), cms_results: Iterable[FileResult] = ()) -> None:
    from openpyxl.cell import WriteOnlyCell

    book = Workbook(write_only=True)

    def report_cells(sheet, values):
        for value in values:
            if isinstance(value, str) and (value.startswith("=") or value in ERROR_CODES):
                cell = WriteOnlyCell(sheet, value=value)
                cell.data_type = "s"
                yield cell
            else:
                yield value

    def append(sheet, values):
        sheet.append(report_cells(sheet, values))

    summary = book.create_sheet("Summary")
    append(summary, ["Database", "; ".join(str(item.path) for item in databases) if databases else str(database.path)])
    append(summary, ["Database sheet", "See each comparison below" if len(databases) > 1 else database.sheet])
    append(summary, ["Database match column", "See each comparison below" if len(databases) > 1 else database.column])
    append(summary, ["Ignore letter case", str(options.ignore_case)])
    append(summary, ["Trim outer spaces", str(options.trim_spaces)])
    append(summary, ["Created", datetime.now().isoformat(timespec="seconds")])
    append(summary, [])
    append(summary, ["File", "Full path", "Sheet", "Match column", "Rows", "Matched rows", "Not found", "Blank key", "Error", "Report sheet",
                     "Comparison", "Different rows", "Extra rows", "Missing database rows", "Missing columns", "Extra columns", "Differences sheet", "Missing rows sheet",
                     "Scope", "Fields checked", "Unchecked file columns", "Mappings sheet",
                     "FLOW_STAGE", "File identifier column", "Database match column", "Database", "Database sheet",
                     "Skipped database rows", "Skipped database rows sheet", "Check notes"])

    def lookup_sheet_for(page):
        lookup_sheet = book.create_sheet("Lookup matches" if page == 1 else f"Lookup matches {page}")
        lookup_sheet.freeze_panes = "C2"
        for column, width in zip("ABCDEFGHIJK", (32, 32, 15, 30, 18, 12, 24, 30, 18, 16, 25)):
            lookup_sheet.column_dimensions[column].width = width
        append(lookup_sheet, ["Blast lookup value", "Database lookup value", "Row result", "Blast file",
                              "Blast sheet", "Blast row", "Blast lookup column", "Database",
                              "Database sheet", "Database row", "Database lookup column"])
        return lookup_sheet

    lookup_page = 1
    lookup_sheet = lookup_sheet_for(lookup_page)
    lookup_rows = 1
    for index, result in enumerate(chain(results, cms_results), 1):
        row_database = result.database_source or database
        if not result.error:
            for match in result.lookup_matches:
                if lookup_rows == 1_048_576:
                    lookup_sheet.auto_filter.ref = f"A1:K{lookup_rows}"
                    lookup_page += 1
                    lookup_sheet = lookup_sheet_for(lookup_page)
                    lookup_rows = 1
                append(lookup_sheet, [str(match.blast_value), str(match.database_value), match.status,
                                      result.source.path.name, result.source.sheet, match.blast_row,
                                      result.source.column, row_database.path.name, row_database.sheet,
                                      match.database_row, match.database_column])
                lookup_rows += 1
        name = f"File {index:03d}"
        append(summary, [result.source.path.name, str(result.source.path), result.source.sheet,
                         result.source.column, len(result.records), result.count("MATCHED"),
                         result.count("NOT FOUND"), result.count("BLANK KEY"), result.error, name,
                         result.verdict, result.count("DIFFERENT"), result.count("EXTRA ROW"), len(result.missing_rows),
                         ", ".join(result.missing_columns), ", ".join(result.extra_columns), f"Differences {index:03d}",
                         f"Missing {index:03d}" if result.comparison_mode != "Uploaded rows" else "",
                         result.comparison_mode,
                         "; ".join(f"{item.file_column} → {item.database_column} ({item.comparison})" for item in result.mappings),
                         ", ".join(result.ignored_columns), f"Mappings {index:03d}" if result.comparison_mode == "Uploaded rows" else "",
                         result.flow_stage, result.flow_stage_column, result.database_match_column or row_database.column,
                         str(row_database.path), row_database.sheet,
                         len(result.skipped_database_rows), f"Skipped DB {index:03d}" if result.skipped_database_rows else "",
                         " ".join(result.validation_notes)])
        if result.skipped_database_rows:
            skipped = book.create_sheet(f"Skipped DB {index:03d}")
            append(skipped, ["Database source row", "Lookup column", "Reason"])
            for number in result.skipped_database_rows:
                append(skipped, [number, result.database_match_column or row_database.column, "Blank lookup value; excluded from comparison"])
        detail = book.create_sheet(name)
        detail.freeze_panes = "D2"
        resolved_cms = result.cms_agent_names is not None
        append(detail, ["Source row", "Result", "Database row(s)", *result.headers,
                        *(["Matched CMS agent full name"] if resolved_cms else [])])
        for number, status, matches, values in result.records:
            append(detail, [number, status, matches, *values,
                            *([result.cms_agent_names.get(number, "")] if resolved_cms else [])])
        if result.error:
            append(detail, ["ERROR", result.error])
        differences = book.create_sheet(f"Differences {index:03d}")
        differences.freeze_panes = "A2"
        append(differences, ["Source row", "Database row", "Column", "File value", "Database value"])
        for difference in result.differences:
            append(differences, difference)
        differences.auto_filter.ref = f"A1:E{len(result.differences) + 1}"
        if not options.manual and is_cimb_database(result.database_headers) and is_cimb_email_blast(result.headers):
            field_issues = book.create_sheet(f"Field issues {index:03d}")
            append(field_issues, ["File column", "Database column", "Rows with differences"])
            for item in result.mappings:
                label = item.file_column if item.file_column == item.database_column else f"{item.file_column} → {item.database_column}"
                count = sum(difference[2] in {label, item.file_column} for difference in result.differences)
                append(field_issues, [item.file_column, item.database_column, count])
        if result.comparison_mode == "Uploaded rows":
            mapping_sheet = book.create_sheet(f"Mappings {index:03d}")
            mapping_sheet.freeze_panes = "A2"
            append(mapping_sheet, ["File column", "Database column", "Comparison", "Coverage", "Rule"])
            mapped = {item.file_column: item for item in result.mappings}
            profile_headers = [] if options.manual and result.source.mappings is not None else result.headers
            for header in result.headers:
                item = mapped.get(header)
                if header == result.flow_stage_column:
                    lookup_column = result.database_match_column or row_database.column
                    append(mapping_sheet, [header, "", "", "FILE IDENTIFIER",
                                           f"Labels the file; row data is compared against database records by {lookup_column}"])
                elif item is None:
                    rule = result.unchecked_reasons.get(header, "No database mapping selected")
                    if is_salad_endo_pair(profile_headers, result.database_headers,
                                          result.source.column, result.database_match_column):
                        if header.casefold() == "agentcode":
                            rule = "Staff assignments are not compared with Collector; only account number, name and email are checked"
                        elif header.casefold() in CHCODE_ALIASES[1:]:
                            rule = "Not used for this layout; accountnumber identifies the caseAccountNo record"
                    append(mapping_sheet, [header, "", "", "NOT CHECKED", rule])
                else:
                    rule = {"Text": "Uses case and space options", "Number": "Numeric equality; commas ignored",
                            "Currency": "Rounded half-up to two decimal places; commas ignored",
                            "Product": "Credit Card = CARDS; Personal Loan = LOAN",
                            "Phone": "Matches the phone number for the same CHCODE; Philippine mobile formats +639 / 639 / 09 / 9 are equivalent; other values use text comparison"}[item.comparison]
                    if is_salad_endo_pair(profile_headers, result.database_headers,
                                          result.source.column, result.database_match_column):
                        rule = ("Finds database rows by accountnumber = caseAccountNo; all mapped fields must match the same row"
                                if header == result.source.column else
                                "Compares the value on the same caseAccountNo record; uses case and space options")
                    if item.comparison == "Phone" and item.file_column == result.source.column:
                        rule = "Finds database rows by phone; all mapped fields must match the same row. Philippine mobile formats +639 / 639 / 09 / 9 are equivalent; other values use text comparison"
                    if is_datagrid_balance_viber_pair(profile_headers, result.database_headers,
                                                      result.source.column, result.database_match_column):
                        rule += "; all checked values must match the same database row"
                    if is_datagrid_pl_viber_pair(profile_headers, result.database_headers,
                                                 result.source.column, result.database_match_column):
                        if item.file_column == result.source.column:
                            rule = "Finds database rows by Debtor ID; all mapped fields must match the same row"
                        elif item.comparison == "Phone":
                            rule = "Matches the phone number for the same Debtor ID; a nonblank phone is required. Philippine mobile formats +639 / 639 / 09 / 9 are equivalent; other values use text comparison"
                        else:
                            rule = "Compares the value on the same database row as Debtor ID; uses case and space options"
                    if result.source.database_column:
                        lookup_column = result.database_match_column
                        comparison_rule = {
                            "Text": "Uses case and space options",
                            "Number": "Numeric equality; commas ignored",
                            "Currency": "Rounded half-up to two decimal places; commas ignored",
                            "Product": "Credit Card = CARDS; Personal Loan = LOAN",
                            "Phone": "A nonblank phone is required; Philippine mobile formats +639 / 639 / 09 / 9 are equivalent; other values use text comparison",
                        }[item.comparison]
                        rule = (f"Finds database rows by {item.file_column} = {lookup_column}; all mapped fields must match the same row; "
                                if item.file_column == result.source.column else
                                f"Compares the value on the same {lookup_column} database record; ") + comparison_rule
                    if item.comparison == "Text" and (is_customer_name_column(item.database_column)
                                                      or (not result.source.database_column
                                                          and is_customer_name_column(item.file_column))):
                        rule += "; question marks are ignored in customer names"
                        rule += "; replacement character U+FFFD matches only a corresponding Ñ/ñ; other letters must match"
                    if is_cimb_database(result.database_headers) and is_cimb_email_blast(profile_headers):
                        if header.casefold() == "primary_key":
                            rule = "Full loan account number must match exactly; scientific notation never passes; rounded digits cannot be recovered"
                        elif header.casefold() == "product":
                            rule = "PERSONAL LOAN = PLOAN CO / PLOAN PCO; LAZPAY = LAZPAY CO / LAZPAY PCO; other values require text equality"
                        rule += f"; all {len(result.mappings)} checked fields must match the same database record"
                    if (item.file_column != result.source.column and _is_maya_campaign_name(item)
                            and is_maya_email_pair(profile_headers, result.database_headers)):
                        rule = "Checks the first initial from NAME and the full LAST_NAME on the same account using the case and space options"
                    if (item.comparison == "Text" and item.file_column != result.source.column
                            and re.sub(r"[^a-z0-9]", "", item.database_column.casefold()) == "lastname"
                            and is_hsbc_mobile_pair(profile_headers, result.database_headers,
                                                    result.source.column, result.database_match_column)):
                        rule += "; leading Mr./Ms., Mr. and Ms. titles are ignored; surname and suffixes remain checked on the same CHCODE"
                    append(mapping_sheet, [header, item.database_column, item.comparison, "CHECKED", rule])
        else:
            missing = book.create_sheet(f"Missing {index:03d}")
            missing.freeze_panes = "B2"
            append(missing, ["Database row", *result.database_headers])
            for number, values in result.missing_rows:
                append(missing, [number, *values])
    if len(databases) > 1:
        file_count = len(results) // len(databases)
        for index in range(file_count):
            comparisons = [results[db_index * file_count + index] for db_index in range(len(databases))]
            combined = book.create_sheet(f"Combined {index + 1:03d}")
            combined.freeze_panes = "C2"
            original = next((item for item in comparisons if item.records), comparisons[0])
            append(combined, ["Source row", "Overall result",
                              *[label for db_index, item in enumerate(databases, 1)
                                for label in (f"{db_index}. {item.path.name}: result", f"{db_index}. {item.path.name}: database row")],
                              *original.headers])
            records = [{row[0]: row for row in item.records} for item in comparisons]
            row_numbers = sorted({number for record_map in records for number in record_map})
            for number in row_numbers:
                statuses = ["ERROR" if item.error or number not in record_map else record_map[number][1]
                            for item, record_map in zip(comparisons, records)]
                overall = "MATCHED" if all(status == "MATCHED" for status in statuses) else "NEEDS REVIEW"
                values = next(record_map[number][3] for record_map in records if number in record_map)
                append(combined, [number, overall,
                                  *[value for status, record_map in zip(statuses, records)
                                    for value in (status, record_map[number][2] if number in record_map else "")], *values])
            for db_index, item in enumerate(comparisons, 1):
                if item.error:
                    append(combined, ["ERROR", f"{db_index}. {databases[db_index - 1].path.name}: {item.error}"])
    lookup_sheet.auto_filter.ref = f"A1:K{lookup_rows}"
    summary.freeze_panes = "A9"
    # Save beside the destination first, then replace atomically.
    import os
    import tempfile
    if not isinstance(path, (str, os.PathLike)):
        try:
            book.save(path)
        finally:
            book.close()
        return
    destination = Path(path)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(dir=destination.parent, suffix=".xlsx", delete=False) as stream:
            temporary = Path(stream.name)
        book.save(temporary)
        os.replace(temporary, destination)
    finally:
        book.close()
        if temporary is not None:
            temporary.unlink(missing_ok=True)
