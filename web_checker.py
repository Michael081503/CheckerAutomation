"""Session-friendly upload adapter for the existing file comparison engine.

No Streamlit dependency here: each check gets its own temporary directory, and
the returned result uses uploaded filenames rather than temporary server paths.
"""

from __future__ import annotations

import hashlib
import io
import json
import tempfile
from contextlib import ExitStack
from dataclasses import asdict, dataclass, field, replace
from functools import cached_property
from pathlib import Path
from typing import Callable, Sequence

from checker import (
    CHCODE_ALIASES, ColumnMapping, FileResult, Options, Source, Table, balance_viber_database_fields, check_files, chcode_columns, export_report,
    MAYA_DATABASE_HEADERS, is_maya_database, is_maya_email_pair,
    is_mbtc_woff_database, is_mbtc_woff_email_pair,
    find_header, is_bpi_xdays_email_pair, is_cimb_database, is_cimb_email_blast, is_scientific_identifier, is_datagrid_balance_viber_blast, is_datagrid_pl_viber_blast, is_datagrid_viber_blast, is_filename_identified_pair, is_hsbc_sms_discount_blast, is_salad_endo_database, is_salad_endo_pair, is_salad_ml_database, match_column, normalize, open_table_reader, phone_column, preview_header, read_table, sheet_names, suggest_mappings,
)
from auto_match import database_key_candidates, has_identifier_header, infer_additional_fields, infer_headerless_lookup, infer_layout, is_assignment_template
from cms_checker import CmsWorksheetError, check_cms_table, find_cms_table, read_cms_roster

AUTO_DETECTION_VERSION = 40
AUTOMATIC_OPTIONS = Options(mapped_fields=True, require_flow_stage=True, allow_missing_flow_stage=True)


@dataclass(frozen=True)
class Upload:
    name: str
    data: bytes

    @cached_property
    def fingerprint(self) -> str:
        digest = hashlib.sha256(self.name.encode("utf-8") + b"\0")
        digest.update(self.data)
        return digest.hexdigest()

    @cached_property
    def password_required(self) -> bool:
        if Path(self.name).suffix.lower() not in {".xlsx", ".xlsm"} or not self.data.startswith(
                b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
            return False
        try:
            from olefile import OleFileIO
        except ImportError:
            return True
        try:
            with OleFileIO(io.BytesIO(self.data)) as container:
                return container.exists("EncryptionInfo") and container.exists("EncryptedPackage")
        except (OSError, ValueError):
            return False


class WorkbookUnlockError(ValueError):
    """A message safe to show in the workbook password form."""


def excel_password_required(upload: Upload) -> bool:
    """Office wraps encrypted .xlsx and .xlsm files in an OLE container."""
    return (upload if isinstance(upload, Upload) else Upload(upload.name, upload.data)).password_required


def unlock_excel_upload(upload: Upload, password: str) -> Upload:
    if not password:
        raise WorkbookUnlockError("Enter the workbook password.")
    try:
        from msoffcrypto import OfficeFile
        from msoffcrypto.exceptions import InvalidKeyError
    except ImportError:
        raise WorkbookUnlockError("Install the app requirements to enable Excel password support.") from None

    with io.BytesIO(upload.data) as encrypted, io.BytesIO() as decrypted:
        try:
            workbook = OfficeFile(encrypted)
            try:
                workbook.load_key(password=password, verify_password=True)
            except InvalidKeyError:
                raise WorkbookUnlockError("Incorrect password. Try again.") from None
            workbook.decrypt(decrypted, verify_integrity=True)
        except WorkbookUnlockError:
            raise
        except Exception:
            raise WorkbookUnlockError("Could not unlock this workbook. Check that the file opens in Excel.") from None
        return Upload(upload.name, decrypted.getvalue())


@dataclass(frozen=True)
class Inspection:
    sheets: tuple[str, ...]
    sheet: str
    headers: tuple[str, ...]
    column: str
    header_row: int | None = 1
    has_headers: bool = True


@dataclass(frozen=True)
class UploadedSource:
    upload: Upload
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
class PreparedUpload:
    source: UploadedSource
    inspection: Inspection | None = None
    error: str = ""
    note: str = ""
    inferred: bool = False
    mapping_evidence: tuple[dict, ...] = ()


@dataclass(frozen=True)
class PreparedCheck:
    database: UploadedSource | None
    database_info: Inspection | None
    files: tuple[PreparedUpload, ...] = ()
    database_error: str = ""
    database_sheets: tuple[str, ...] = ()
    database_table: Table | None = field(default=None, repr=False, compare=False)


@dataclass(frozen=True)
class PreparedCmsFile:
    upload: Upload
    sheet: str = ""
    error: str = ""


@dataclass
class CheckRun:
    database: Source
    options: Options
    results: list[FileResult]
    databases: tuple[Source, ...] = ()
    cms_results: tuple[FileResult, ...] = ()

    @cached_property
    def report(self) -> bytes:
        with io.BytesIO() as stream:
            export_report(stream, self.database, self.options, self.results, databases=self.databases,
                          cms_results=self.cms_results)
            return stream.getvalue()

    @property
    def all_results(self) -> list[FileResult]:
        return [*self.results, *self.cms_results]

    @property
    def matched_in_all(self) -> int:
        """Count each source row once, requiring success in every database."""
        if len(self.databases) <= 1:
            return sum(result.count("MATCHED") for result in self.results if not result.error)
        file_count = len(self.results) // len(self.databases)
        matched = 0
        for index in range(file_count):
            sets = [{row[0] for row in result.records if row[1] == "MATCHED"} if not result.error else set()
                    for result in self.results[index::file_count]]
            matched += len(set.intersection(*sets))
        return matched


def clean_filename(name: str) -> str:
    """Remove client paths on both Windows and Linux, without losing extensions."""
    result = name.replace("\\", "/").rsplit("/", 1)[-1]
    if result in {"", ".", ".."} or "\0" in result:
        raise ValueError("The uploaded file has an invalid filename.")
    return result


def _write_upload(directory: Path, upload: Upload) -> Path:
    directory.mkdir(parents=True, exist_ok=True)
    path = directory / clean_filename(upload.name)
    path.write_bytes(upload.data)
    return path


def upload_sheets(upload: Upload) -> tuple[str, ...]:
    with io.BytesIO(upload.data) as source:
        return tuple(sheet_names(Path(clean_filename(upload.name)), source=source))


def inspect_upload(upload: Upload, sheet: str | None = None, *, has_headers: bool = True,
                   header_row: int | None = None) -> Inspection:
    if header_row is not None:
        if not has_headers:
            raise ValueError("Choose a positive header row number for a file with headers.")
        with io.BytesIO(upload.data) as source:
            names, table = preview_header(Path(clean_filename(upload.name)), source, sheet, header_row)
        return Inspection(tuple(names), table.sheet, tuple(table.headers), "", table.header_row)
    with tempfile.TemporaryDirectory(prefix="chcode_inspect_") as folder:
        path = _write_upload(Path(folder), upload)
        with open_table_reader(path) as (names, read):
            table = read(sheet or names[0], headers_only=True, has_headers=has_headers)
        column = match_column(table.headers)
        return Inspection(tuple(names), table.sheet, tuple(table.headers), column, table.header_row, has_headers)


def saved_cms_reference() -> Upload | None:
    path = Path(__file__).with_name("cms_agent_reference.enc")
    if path.is_file():
        return Upload("CMS agent reference.xlsx", path.read_bytes())
    return None


def prepare_cms_files(files: list[Upload], *,
                      file_sheets: Sequence[str | None] | None = None) -> tuple[PreparedCmsFile, ...]:
    if not files:
        return ()
    prepared = []
    sheets = file_sheets if file_sheets is not None else (None,) * len(files)
    with tempfile.TemporaryDirectory(prefix="cms_detect_") as folder:
        for index, (upload, sheet) in enumerate(zip(files, sheets, strict=True)):
            if excel_password_required(upload):
                continue
            try:
                path = _write_upload(Path(folder) / str(index), upload)
                table = find_cms_table(path, sheet)
                if table is not None:
                    prepared.append(PreparedCmsFile(upload, table.sheet))
            except CmsWorksheetError as error:
                prepared.append(PreparedCmsFile(upload, error=str(error)))
            except Exception:
                continue
    return tuple(prepared)


def _key_column(table: Table, database_keys: set[str], database_headers=()) -> tuple[str, str]:
    """Choose one lookup for the entire file; unmatched rows never switch keys."""
    if is_mbtc_woff_email_pair(table.headers, database_headers):
        return match_column(table.headers, database_headers), (
            "MBTC write-off layout detected. Account number, email, outstanding balance and "
            "maximum discount are checked on the same row. Amounts are compared to two decimal places.")
    if is_cimb_database(database_headers) and is_cimb_email_blast(table.headers):
        position = table.headers.index(find_header(table.headers, "primary_key"))
        unavailable = sum(is_scientific_identifier(values[position])
                          or not normalize(values[position], Options())
                          or normalize(values[position], Options()) not in database_keys for _, values in table.rows)
        if unavailable:
            return find_header(table.headers, "email"), (
                f"CIMB email check: {unavailable:,} account keys are blank, use scientific notation, or are not found. "
                "Email matches EMAIL ADDRESS; name and PRODUCT must match the same database row. "
                "Account numbers are NOT CHECKED for this file. cc, bcc and indexone_uid remain NOT CHECKED")
        return find_header(table.headers, "primary_key"), (
            "CIMB layout detected; primary_key matches LOAN ACCOUNT NO.; email, name and PRODUCT "
            "are checked against EMAIL ADDRESS, CUST_NAME and PLACEMENT on the same account. "
            "cc, bcc and indexone_uid remain NOT CHECKED")
    if is_maya_email_pair(table.headers, database_headers):
        return match_column(table.headers, database_headers), (
            "MAYA endorsement detected. primary_key matches ACCOUNT NUMBER. First initial, surname and email must match the same account.")
    if is_bpi_xdays_email_pair(table.headers, database_headers):
        return match_column(table.headers, database_headers), "BPI PL XDAYS layout detected. lan matches ACCOUNT NUMBER. Email, name and past-due amounts are checked on the same account."
    if is_salad_endo_pair(table.headers, database_headers):
        return match_column(table.headers, database_headers), "SBF endorsement layout detected (SALAD / PL); accountnumber matches caseAccountNo; email and chname are checked on the same account. Staff assignments are not checked"
    if (is_salad_endo_database(database_headers) and not find_header(database_headers, "CHCODE")
            and not find_header(table.headers, "CHCODE")):
        raise ValueError("SBF endorsement email files require accountnumber, chname, and email columns.")
    if is_datagrid_pl_viber_blast(table.headers):
        return match_column(table.headers), "PL Viber layout detected; Debtorid matches DataGrid Debtor ID; FullName and Phone are checked against Name and Last Called No. on the same row"
    if is_datagrid_balance_viber_blast(table.headers):
        fields = balance_viber_database_fields(database_headers)
        if fields and "level" not in fields:
            return match_column(table.headers), "Balance Viber layout detected; Phone matches DataGrid Last Called No.; FullName and OB are checked against Name and Balance on the same row. Level, Monthly, Terms, and Promo have no confirmed database mapping or calculation rule"
        return match_column(table.headers), "Balance Viber layout detected; Phone matches DataGrid Phone; FullName, OB, and Level are checked against Name, OB, and Level on the same row. Monthly, Terms, and Promo have no confirmed calculation rule"
    if is_datagrid_viber_blast(table.headers):
        return match_column(table.headers), "SALAD Viber layout detected; Phone matches DataGrid Last Called No. and FullName is checked against Name on the same row"
    if is_hsbc_sms_discount_blast(table.headers):
        return match_column(table.headers), "HSBC SMS discount layout detected; CHCODE identifies the customer; mobile, name, last name and product type are checked on the same database row. Discount and unnamed columns remain NOT CHECKED"
    chcode = find_header(table.headers, "CHCODE")
    if chcode:
        return chcode, "CHCODE header detected"
    candidates = chcode_columns(table.headers)
    if not candidates:
        return "", ""
    values = {header: [normalize(row[table.headers.index(header)], Options()) for _, row in table.rows]
              for header in candidates}
    scores = {header: sum(bool(value) and value in database_keys for value in values[header])
              for header in candidates}
    best = max(scores.values())
    tied = [header for header in candidates if scores[header] == best]
    preferred = match_column(table.headers)
    # Identical columns are interchangeable for lookup. Prefer primary_key,
    # including the SBF layout, while still comparing both identifier fields.
    if len(tied) == 2 and best > 0 and values[tied[0]] == values[tied[1]]:
        selected = tied[0]
    else:
        selected = preferred if preferred in tied else tied[0]
    note = f"{selected}: {scores[selected]:,} of {len(table.rows):,} rows found in the database"
    if is_salad_ml_database(database_headers):
        note += "; SALAD master list: identifiers, account, financing number, name and email are checked on the same UID Code/Old IC record"
    return selected, note


def _detect_file_table(path: Path, sheet: str, database: Table,
                       database_keys: set[str]) -> tuple[Table, bool]:
    """Read raw rows when the first row could be data instead of headers."""
    known_headers = {name.casefold() for name in database.headers} | set(CHCODE_ALIASES) | {
        "flow_stage", "email", "cc", "bcc",
        "name", "chname", "accountnumber", "financingnumber", "formatted mobile",
        "lastname", "producttype", "product_type", "chname_format", "ob_at_endorsement",
    }
    headered = raw = None
    header_error = raw_error = ""
    try:
        headered = read_table(path, sheet)
    except ValueError as error:
        header_error = str(error)
    if headered is not None:
        key = match_column(headered.headers, database.headers)
        recognized = sum(header.casefold() in known_headers or bool(phone_column([header]))
                         for header in headered.headers)
        if key and headered.header_row == 1 and recognized >= 2:
            return headered, True
    try:
        raw = read_table(path, sheet, has_headers=False, allow_single_column=True)
    except ValueError as error:
        raw_error = str(error)

    if headered is not None:
        first_key_matches = bool(raw and raw.rows and any(
            normalize(value, Options()) in database_keys for value in raw.rows[0][1]))
        if key:
            earlier_data = bool(raw and any(
                number < headered.header_row
                and (any(normalize(value, Options()) in database_keys for value in values)
                     or (recognized < 2 and len(values) > 1 and bool(normalize(values[1], Options()))))
                for number, values in raw.rows))
            first_row_is_data = bool(raw and raw.rows and recognized < 2 and (
                first_key_matches
                or (headered.headers.index(key) == 1 and key.casefold() == "chcode")))
            if not earlier_data and not first_row_is_data:
                return headered, True
        elif (recognized >= 2 or phone_column(headered.headers)) and not first_key_matches:
            message = "The file has headers but no CHCODE, primary_key, or indexone_uid column."
            if phone_column(headered.headers):
                message += " CHCODE is required to compare phone numbers for the same account."
            raise ValueError(message)
    if raw is not None:
        # A malformed named header must not become data and bypass validation.
        first = next((values for _, values in raw.rows if len(values) == 1
                      or any(value is not None and str(value).strip() for value in values[1:])), ())
        named = {str(value).strip().casefold() for value in first if value is not None}
        if sum(name in known_headers or bool(phone_column([name])) for name in named) >= 2 and not (
                any(normalize(value, Options()) in database_keys for value in first)):
            raise ValueError(header_error or "The file has headers but no supported CHCODE column.")
        return raw, False
    raise ValueError(header_error or raw_error or "The selected worksheet is empty.")


def _select_mbtc_worksheet(candidates: list[tuple[Table, str, bool]], files: list[Upload],
                           file_sheets: Sequence[str | None], root: Path) -> tuple[Table, str, bool]:
    """Select a single worksheet that contains every account found across the candidates."""
    options = Options()
    campaign_keys = set()
    for index, (upload, file_sheet) in enumerate(zip(files, file_sheets, strict=True)):
        try:
            path = _write_upload(root / "files" / str(index), upload)
            with open_table_reader(path) as (names, read):
                # Leave multi-sheet campaigns to the normal worksheet picker.
                if file_sheet is None and len(names) != 1:
                    continue
                sheet = file_sheet or names[0]
                master_headers = candidates[0][0].headers
                if not is_mbtc_woff_email_pair(read(sheet, headers_only=True).headers, master_headers):
                    continue
                campaign = read(sheet)
        except Exception:
            # File detection below reports unreadable or malformed uploads.
            continue
        position = campaign.headers.index(find_header(campaign.headers, "primary_key"))
        campaign_keys.update(normalize(values[position], options) for _, values in campaign.rows)
    campaign_keys.discard("")

    matches = []
    for table, column, _ in candidates:
        position = table.headers.index(column)
        keys = {normalize(values[position], options) for _, values in table.rows}
        matches.append(campaign_keys & keys)
    found = set().union(*matches)
    if found and matches.count(found) == 1:
        return candidates[matches.index(found)]
    raise ValueError("Campaign account numbers do not identify a single MBTC worksheet. Select a worksheet.")


def prepare_uploaded_check(database: Upload, files: list[Upload], *,
                           database_sheet: str | None = None, file_sheets: Sequence[str | None] | None = None,
                           retain_database: bool = False) -> PreparedCheck:
    """Detect layouts and optionally carry the parsed database into the upcoming check."""
    sheets = file_sheets if file_sheets is not None else (None,) * len(files)
    with tempfile.TemporaryDirectory(prefix="chcode_detect_") as folder, ExitStack() as readers:
        root = Path(folder)
        database_sheets = ()
        try:
            if excel_password_required(database):
                raise ValueError("Unlock this password-protected workbook to check it.")
            database_path = _write_upload(root / "database", database)
            names, read_database = readers.enter_context(open_table_reader(database_path))
            database_sheets = tuple(names)
            selected_sheets = database_sheets
            if database_sheet is not None:
                if database_sheet not in database_sheets:
                    raise ValueError(f"Worksheet '{database_sheet}' was not found in the database.")
                selected_sheets = (database_sheet,)
            else:
                active_sheet = next((sheet for sheet in database_sheets if sheet.strip().casefold() == "active"), "")
                if active_sheet:
                    try:
                        active_headers = read_database(active_sheet, headers_only=True).headers
                    except ValueError:
                        active_headers = []
                    if is_cimb_database(active_headers) or is_maya_database(active_headers):
                        # These masterfiles use ACTIVE for campaign checks in Automatic mode.
                        selected_sheets = (active_sheet,)
            candidates = []
            database_errors = []
            selected_headers = None
            if (len(selected_sheets) == 1 and files and Path(database.name).suffix.lower() in {".xlsx", ".xlsm"}
                    and all(Path(upload.name).suffix.lower() == ".csv" for upload in files)):
                try:
                    headers = read_database(selected_sheets[0], headers_only=True).headers
                    if is_maya_database(headers):
                        file_headers = [read_table(_write_upload(root / "files" / str(index), upload),
                                                   headers_only=True).headers for index, upload in enumerate(files)]
                        if all(is_maya_email_pair(fields, headers) and not phone_column(fields) for fields in file_headers):
                            selected_headers = MAYA_DATABASE_HEADERS
                except ValueError:
                    # Normal detection below will report malformed uploads.
                    pass
            for sheet in selected_sheets:
                try:
                    table = (read_database(sheet, selected_headers=selected_headers) if selected_headers is not None
                             else read_database(sheet))
                    column = match_column(table.headers)
                    inferred_database = not bool(column)
                    if not column:
                        generic_keys = database_key_candidates(table)
                        column = generic_keys[0] if generic_keys else ""
                    if column:
                        candidates.append((table, column, inferred_database))
                        if len(candidates) > 1 and not all(is_mbtc_woff_database(item.headers)
                                                           for item, _, _ in candidates):
                            break
                except ValueError as error:
                    database_errors.append(str(error))
            if not candidates:
                if database_sheet is not None and not database_errors:
                    raise ValueError(f"Worksheet '{database_sheet}' has no supported database lookup column.")
                raise ValueError(database_errors[0] if database_errors else
                                 "The database must have a CHCODE header (CHCODE, primary_key, or indexone_uid), supported DataGrid headers, or the SBF SALAD / PL endorsement columns: caseNo, caseAccountNo, caseCustomerName, caseCustomerEmail, and Collector.")
            if len(candidates) > 1 and all(is_mbtc_woff_database(item.headers) for item, _, _ in candidates):
                table, database_column, inferred_database = _select_mbtc_worksheet(candidates, files, sheets, root)
            elif len(candidates) > 1:
                raise ValueError("Multiple database worksheets have supported headers. Select a worksheet or upload it as a separate workbook.")
            else:
                table, database_column, inferred_database = candidates[0]
            key_position = table.headers.index(database_column)
            database_keys = {normalize(values[key_position], Options()) for _, values in table.rows}
            database_keys.discard("")
            if not database_keys:
                raise ValueError("The database match column has no nonblank values.")
            database_info = Inspection(database_sheets, table.sheet, tuple(table.headers),
                                       database_column, table.header_row)
            database_source = UploadedSource(database, table.sheet, database_column)
            readers.close()
            del read_database
        except MemoryError:
            return PreparedCheck(None, None, database_error="The database could not be read with the available memory.",
                                 database_sheets=database_sheets)
        except Exception as error:
            return PreparedCheck(None, None, database_error=str(error), database_sheets=database_sheets)

        prepared = []
        for index, (upload, file_sheet) in enumerate(zip(files, sheets, strict=True)):
            try:
                if excel_password_required(upload):
                    raise ValueError("Unlock this password-protected workbook to check it.")
                path = _write_upload(root / "files" / str(index), upload)
                names = tuple(sheet_names(path))
                if file_sheet is not None and file_sheet not in names:
                    raise ValueError(f"Worksheet '{file_sheet}' was not found in {upload.name}.")
                candidates = []
                errors = []
                for sheet in (file_sheet,) if file_sheet is not None else names:
                    try:
                        try:
                            probe = read_table(path, sheet, headers_only=True)
                        except ValueError:
                            try:
                                probe = read_table(path, sheet, headers_only=True, allow_unnamed_headers=True)
                            except ValueError:
                                probe = None
                        headers = probe.headers if probe is not None else []
                        if is_assignment_template(headers):
                            # PARKED has a trailing unnamed debtor-ID column.
                            # Inspect the actual data width before distinguishing
                            # it from a phone-based balance Viber export.
                            probe = read_table(path, sheet, headers_only=True, allow_unnamed_headers=True)
                            headers = probe.headers
                        known_key = match_column(headers, table.headers)
                        # An account value such as C099-ID can resemble a new
                        # identifier header. Give such values the raw check.
                        identifier_header = has_identifier_header(
                            header for header in headers if not any(character.isdecimal() for character in header))
                        first_row_has_key = probe is not None and probe.header_row == 1 and any(
                            normalize(header, Options()) in database_keys for header in headers)
                        named_layout = known_key or identifier_header or any(
                            find_header(table.headers, header) for header in headers)
                        infer = (not is_datagrid_balance_viber_blast(headers)
                                 and (is_assignment_template(headers) or (not first_row_has_key and (
                                     (inferred_database and named_layout) or (not known_key and identifier_header)))))
                        if infer:
                            target = read_table(path, sheet, allow_unnamed_headers=True)
                            layout = infer_layout(target, table)
                            candidates.append((target, True, layout))
                        else:
                            target, has_headers = _detect_file_table(path, sheet, table, database_keys)
                            layout = None if has_headers else infer_headerless_lookup(target, table, database_column)
                            if not has_headers and layout is None and len(target.headers) == 1:
                                raise ValueError("No matching database identifier was found in Column A.")
                            candidates.append((target, has_headers, layout))
                        if len(candidates) > 1:
                            break
                    except ValueError as error:
                        errors.append(str(error))
                if not candidates:
                    raise ValueError(errors[0] if errors else "No file data was found.")
                if len(candidates) > 1:
                    raise ValueError("Multiple worksheets contain file data. Select a worksheet or upload it as a separate workbook.")
                target, has_headers, layout = candidates[0]
                if is_mbtc_woff_database(table.headers) and not is_mbtc_woff_email_pair(target.headers, table.headers):
                    raise ValueError("MBTC write-off email files require primary_key, email, OB, and MAX_DISC columns.")
                column, note = ((layout.file_key, layout.note) if layout else
                                _key_column(target, database_keys, table.headers) if has_headers else (
                                    "CHCODE", f"No headers detected. No ID matches found. Column B was checked against {database_column}, including row 1."))
                if (has_headers and phone_column(target.headers)
                        and layout is None
                        and not is_datagrid_viber_blast(target.headers) and not is_datagrid_pl_viber_blast(target.headers)
                        and not is_datagrid_balance_viber_blast(target.headers)
                        and not find_header(target.headers, "FLOW_STAGE")):
                    note += "; no FLOW_STAGE detected; phone numbers are compared for the same CHCODE"
                info = Inspection(names, target.sheet, tuple(target.headers), column,
                                  target.header_row, has_headers)
                mappings = layout.mappings if layout else None
                evidence = layout.evidence if layout else ()
                database_override = (layout.database_key if layout and (has_headers or layout.database_key != database_column)
                                     else "")
                bpi_xdays = is_bpi_xdays_email_pair(target.headers, table.headers)
                general_layout = (has_headers and not is_assignment_template(target.headers)
                                  and not is_salad_ml_database(table.headers)
                                  and not is_filename_identified_pair(target.headers, table.headers, column, database_column)
                                  and not (layout is None and phone_column(target.headers)
                                           and not find_header(target.headers, "FLOW_STAGE")))
                if general_layout and layout is None:
                    suggested = [item for item in suggest_mappings(target.headers, table.headers, column, database_column)
                                 if item.file_column.casefold() != "flow_stage"]
                    fields, inferred_evidence = infer_additional_fields(target, table, column, database_column, suggested)
                    if fields:
                        mappings = (*suggested, *fields)
                        evidence = (*({"File column": item.file_column, "Database column": item.database_column,
                                       "Comparison": item.comparison, "Evidence": "Detected header or lookup field"}
                                      for item in suggested), *inferred_evidence)
                if (has_headers and is_cimb_database(table.headers) and is_cimb_email_blast(target.headers)
                        and column.casefold() == "email"):
                    database_override = find_header(table.headers, "EMAIL ADDRESS")
                    mappings = tuple(item for item in suggest_mappings(target.headers, table.headers, column, database_override)
                                     if item.file_column.casefold() != "primary_key")
                source = UploadedSource(upload, target.sheet, column,
                                        mappings=mappings,
                                        has_headers=has_headers,
                                        database_column=database_override,
                                        allow_unnamed_headers=layout is not None,
                                        match_any_field=general_layout or bpi_xdays)
                prepared.append(PreparedUpload(source, info, note=note, inferred=bool(evidence),
                                               mapping_evidence=evidence))
            except Exception as error:
                message = str(error)
                source = UploadedSource(upload, file_sheet or "", "CHCODE", detection_error=message)
                prepared.append(PreparedUpload(source, error=message))
        return PreparedCheck(database_source, database_info, tuple(prepared), database_sheets=database_sheets,
                             database_table=table if retain_database and prepared else None)


def run_prepared_check(prepared: PreparedCheck,
                       progress: Callable[[int, int, FileResult], None] | None = None, *,
                       options: Options = AUTOMATIC_OPTIONS) -> CheckRun:
    return run_prepared_checks([prepared], progress, options=options)


def run_prepared_checks(prepared: list[PreparedCheck],
                        progress: Callable[[int, int, FileResult], None] | None = None, *,
                        cms_reference: Upload | None = None, cms_files: tuple[PreparedCmsFile, ...] = (),
                        options: Options = AUTOMATIC_OPTIONS, defer_report: bool = False) -> CheckRun:
    """Check every uploaded file against every database; no database is a fallback."""
    if not prepared and not cms_files:
        raise ValueError("Upload at least one database.")
    for item in prepared:
        if item.database is None or item.database_error:
            raise ValueError(item.database_error or "Upload a valid database first.")
    return run_uploaded_checks([item.database for item in prepared],
                               [[item.source for item in check.files] for check in prepared],
                               options, progress, cms_reference=cms_reference, cms_files=cms_files,
                               database_tables=tuple(item.database_table for item in prepared),
                               defer_report=defer_report)


def configuration_signature(database: UploadedSource, files: list[UploadedSource], options: Options) -> str:
    def describe(source):
        return {"upload": source.upload.fingerprint, "sheet": source.sheet, "column": source.column,
                "mappings": None if source.mappings is None else [asdict(item) for item in source.mappings],
                "has_headers": source.has_headers, "detection_error": source.detection_error,
                "database_column": source.database_column,
                "allow_unnamed_headers": source.allow_unnamed_headers, "match_any_field": source.match_any_field,
                "header_row": source.header_row}
    configuration = {"database": describe(database), "files": [describe(source) for source in files], "options": asdict(options)}
    return hashlib.sha256(json.dumps(configuration, sort_keys=True).encode("utf-8")).hexdigest()


def run_uploaded_check(database: UploadedSource, files: list[UploadedSource], options: Options,
                       progress: Callable[[int, int, FileResult], None] | None = None) -> CheckRun:
    return run_uploaded_checks([database], [files], options, progress)


def _run_cms_files(root: Path, reference: Upload | None, files: tuple[PreparedCmsFile, ...],
                   update: Callable[[int, int, FileResult], None]) -> tuple[Source, list[FileResult]]:
    display_database = Source(Path("CMS agent reference.xlsx"), "", "CMS tag or agent full name")
    roster = None
    reference_error = "The CMS agent reference is unavailable."
    if reference is not None:
        if excel_password_required(reference):
            reference_error = "Unlock the CMS agent reference to check this file."
        else:
            try:
                roster = read_cms_roster(_write_upload(root / "reference", reference))
                display_database = replace(roster.source, path=display_database.path)
            except Exception as error:
                reference_error = str(error)
    results = []
    for index, prepared_file in enumerate(files, 1):
        source = Source(Path(clean_filename(prepared_file.upload.name)), prepared_file.sheet, "CMS")
        try:
            if prepared_file.error or roster is None:
                raise ValueError(prepared_file.error or reference_error)
            path = _write_upload(root / "files" / str(index), prepared_file.upload)
            target = find_cms_table(path, prepared_file.sheet or None)
            if target is None:
                raise ValueError("The file no longer has a CMS header.")
            result = check_cms_table(roster, target)
            result.source = replace(result.source, path=source.path)
        except Exception as error:
            result = FileResult(source, [], [], error=str(error), comparison_mode="Uploaded rows")
        result.database_source = display_database
        results.append(result)
        update(index, len(files), result)
    return display_database, results


def run_uploaded_checks(databases: list[UploadedSource], file_groups: list[list[UploadedSource]], options: Options,
                        progress: Callable[[int, int, FileResult], None] | None = None, *,
                        cms_reference: Upload | None = None, cms_files: tuple[PreparedCmsFile, ...] = (),
                        database_tables: tuple[Table | None, ...] | None = None,
                        defer_report: bool = False) -> CheckRun:
    if len(databases) != len(file_groups) or (not databases and not cms_files):
        raise ValueError("Provide a file group for each database.")
    if any(not files for files in file_groups):
        raise ValueError("Upload at least one file to check.")
    if database_tables is None:
        database_tables = (None,) * len(databases)
    if len(database_tables) != len(databases):
        raise ValueError("Provide one prepared table entry per database.")
    if file_groups:
        expected_files = [item.upload.fingerprint for item in file_groups[0]]
        if any([item.upload.fingerprint for item in files] != expected_files for files in file_groups):
            raise ValueError("Each database must check the same files in the same order.")
    with tempfile.TemporaryDirectory(prefix="chcode_check_") as folder:
        root = Path(folder)
        results = []
        displayed_databases = []
        total = sum(len(files) for files in file_groups) + len(cms_files)
        for db_index, (database, files, table) in enumerate(zip(databases, file_groups, database_tables)):
            database_path = (Path(clean_filename(database.upload.name)) if table is not None else
                             _write_upload(root / "databases" / str(db_index), database.upload))
            database_source = Source(database_path,
                                     database.sheet, database.column, has_headers=database.has_headers,
                                     allow_unnamed_headers=database.allow_unnamed_headers,
                                     header_row=database.header_row)
            sources = [Source(_write_upload(root / "files" / str(db_index) / str(index), source.upload),
                              source.sheet, source.column, source.mappings, source.has_headers,
                              source.detection_error, source.database_column, source.allow_unnamed_headers,
                              source.match_any_field, source.header_row)
                       for index, source in enumerate(files)]
            offset = len(results)

            def update(index, _total, result):
                if progress:
                    progress(offset + index, total, result)

            batch = check_files(database_source, sources, options, update, database_table=table)
            displayed_database = replace(database_source, path=Path(clean_filename(database.upload.name)))
            displayed_databases.append(displayed_database)
            for result, source in zip(batch, files):
                result.source = replace(result.source, path=Path(clean_filename(source.upload.name)))
                result.database_source = displayed_database
            results.extend(batch)
        cms_results = []
        if cms_files:
            offset = len(results)

            def update_cms(index, _total, result):
                if progress:
                    progress(offset + index, total, result)

            cms_database, cms_results = _run_cms_files(root / "cms", cms_reference, cms_files, update_cms)
            if not displayed_databases:
                displayed_databases.append(cms_database)
                results, cms_results = cms_results, []
    run = CheckRun(displayed_databases[0], options, results, tuple(displayed_databases), tuple(cms_results))
    if not defer_report:
        _ = run.report
    return run
