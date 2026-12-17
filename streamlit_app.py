"""Run with: python -m streamlit run streamlit_app.py"""

from __future__ import annotations

import importlib
from collections import Counter
from dataclasses import replace
from html import escape

import streamlit as st

import checker as _checker

# A Cloud update can rerun this file while Python still holds older imports.
# Refresh the engine before importing new symbols, then refresh its dependent
# adapter so detection and comparison use the same release. Ordinary reruns
# keep their module objects and session results.
_engine_refreshed = (not callable(getattr(_checker, "is_datagrid_pl_viber_blast", None))
                     or getattr(_checker, "COMPARISON_VERSION", 0) < 26)
if _engine_refreshed:
    importlib.invalidate_caches()
    importlib.reload(_checker)

import web_checker as _web_checker

if _engine_refreshed or getattr(_web_checker, "AUTO_DETECTION_VERSION", 0) < 38:
    importlib.invalidate_caches()
    import auto_match as _auto_match
    import cms_checker as _cms_checker
    importlib.reload(_auto_match)
    importlib.reload(_cms_checker)
    importlib.reload(_web_checker)

from checker import ColumnMapping, Options, balance_viber_database_fields, find_header, is_cimb_database, is_customer_name_column, is_datagrid_balance_viber_blast, is_datagrid_pl_viber_blast, is_datagrid_salad_email_blast, is_datagrid_viber_blast, is_hsbc_mobile_pair, is_salad_endo_pair, is_salad_ml_database, phone_column, suggest_manual_mappings
from web_checker import (AUTOMATIC_OPTIONS, AUTO_DETECTION_VERSION, PreparedCheck, PreparedUpload, Upload,
                         UploadedSource, WorkbookUnlockError, configuration_signature, excel_password_required,
                         inspect_upload, prepare_cms_files, prepare_uploaded_check,
                         run_prepared_checks, saved_cms_reference, unlock_excel_upload, upload_sheets)

PREVIEW_LIMIT = 500
PASSED = {"EXACT MATCH", "MAPPED ROWS MATCH", "SAME ROWS"}


def clear_files():
    epoch = st.session_state.get("upload_epoch", 0) + 1
    mode = st.session_state["check_mode"]
    st.session_state.clear()
    st.session_state.upload_epoch = epoch
    st.session_state.check_mode = mode


def read_uploads(files, cache_key):
    previous = st.session_state.get(cache_key, {})
    current = {}
    uploads = []
    for file in files:
        data = file.getvalue()
        key = (file.name, id(data))
        upload = previous.get(key)
        if not isinstance(upload, Upload):
            upload = Upload(file.name, data)
        current[key] = upload
        uploads.append(upload)
    st.session_state[cache_key] = current
    return uploads


def text(value):
    return "" if value is None else str(value)


def comparison_text(value):
    value = text(value)
    return value if value.strip() else "(blank)"


def reset_results():
    st.session_state.pop("check_run", None)
    st.session_state.pop("check_signature", None)


def unlock_workbook(upload, fingerprint, password_key):
    password = st.session_state.pop(password_key, "")
    try:
        st.session_state.setdefault("unlocked_workbooks", {})[fingerprint] = unlock_excel_upload(upload, password)
    except WorkbookUnlockError as error:
        st.session_state.setdefault("workbook_unlock_errors", {})[fingerprint] = str(error)


def prompt_for_workbook_passwords(uploads, *, keep_unlocked=None):
    upload_keys = [upload.fingerprint if excel_password_required(upload) else None for upload in uploads]
    protected = {key: upload for key, upload in zip(upload_keys, uploads) if key is not None}
    unlocked = st.session_state.get("unlocked_workbooks", {})
    for key in unlocked.keys() - protected.keys() - {keep_unlocked}:
        del unlocked[key]
    if protected or unlocked:
        st.session_state.unlocked_workbooks = unlocked
    else:
        st.session_state.pop("unlocked_workbooks", None)
    errors = st.session_state.pop("workbook_unlock_errors", {})
    for key, upload in protected.items():
        if key in unlocked:
            continue
        password_key = f"workbook_password_{key}"
        with st.form(f"unlock_form_{key}", clear_on_submit=True):
            st.text_input(f"Password for {upload.name}", type="password", key=password_key)
            st.form_submit_button("Unlock file", on_click=unlock_workbook, args=(upload, key, password_key))
            if key in errors:
                st.error(errors[key])
    return [unlocked.get(key, upload) for key, upload in zip(upload_keys, uploads)]


def apply_style():
    st.markdown("""
<style>
    :root {color-scheme: dark; --new-year-gold: #ffd489;}
    .stMainBlockContainer {width: 100%; max-width: none; padding: 2.5rem 1.5rem 3rem;}
    h1 {font-size: 2.2rem !important; letter-spacing: -0.06rem;}
    h3 {font-size: 1.15rem !important;}
    .new-year-banner {
        position: relative;
        isolation: isolate;
        overflow: hidden;
        display: flex;
        align-items: center;
        min-height: 11rem;
        padding: 1.5rem clamp(1.125rem, 4vw, 3rem);
        border: 1px solid #5b456e;
        border-radius: 20px;
        background:
            radial-gradient(ellipse at 79% 100%, #482559 0%, transparent 58%),
            linear-gradient(110deg, #1a1427 12%, #201633 57%, #231333);
    }
    .new-year-title {position: relative; z-index: 1;}
    .new-year-title h1 {padding: 0; color: #fff6e7;}
    .new-year-title .new-year-greeting {
        margin: 0 0 0.35rem;
        color: var(--new-year-gold);
        font-size: 0.78rem;
        font-weight: 700;
        letter-spacing: 0.13em;
        text-transform: uppercase;
    }
    .new-year-fireworks {
        position: absolute;
        inset: 0 0 0 37%;
        pointer-events: none;
        background:
            radial-gradient(circle at 25% 28%, #ffe2a9 0.8px, transparent 1.7px),
            radial-gradient(circle at 45% 77%, #e2b7ff 0.9px, transparent 1.8px),
            radial-gradient(circle at 58% 20%, #fff3d6 0.8px, transparent 1.8px),
            radial-gradient(circle at 85% 24%, #ffd2e2 0.9px, transparent 1.8px),
            radial-gradient(circle at 92% 70%, #ffe6af 0.9px, transparent 1.8px);
    }
    .new-year-firework {position: absolute; font-size: clamp(0.7rem, 1.4vw, 1.1rem);}
    .new-year-firework:nth-child(1) {left: 69%; top: 45%; color: #ffd489; --delay: 0s;}
    .new-year-firework:nth-child(2) {left: 29%; top: 48%; color: #c5a5ff; --delay: 0.9s;}
    .new-year-firework:nth-child(3) {left: 53%; top: 60%; color: #ff9bc2; --delay: 1.8s;}
    .new-year-firework::before, .new-year-firework::after {
        content: "";
        position: absolute;
        width: 0.25em;
        border-radius: 50%;
        filter: drop-shadow(0 0 0.34em currentColor);
    }
    .new-year-firework::before {
        height: 0.25em;
        box-shadow:
            0 -4.7em 0 0.05em, 2.1em -4em, 3.9em -2.5em 0 0.05em, 4.7em -0.65em,
            4.4em 1.65em, 3em 3.45em 0 0.04em, 1em 4.3em, -1.2em 4.6em 0 0.025em,
            -3.3em 3.2em, -4.65em 1.2em 0 0.045em, -4.4em -1em, -3.6em -3em, -1.8em -4.1em,
            0.4em -2.8em, 1.85em -2em, 2.55em -0.4em, 2.1em 1.3em, 0.5em 2.75em,
            -0.95em 2.35em, -2.3em 1em, -2.6em -0.65em, -1.75em -1.85em;
        animation: new-year-burst 5s ease-out var(--delay) infinite both;
    }
    .new-year-firework::after {
        height: 2.4em;
        background: linear-gradient(#fff6e7, currentColor 32%, transparent);
        animation: new-year-launch 5s ease-out var(--delay) infinite both;
    }
    @keyframes new-year-launch {
        0% {opacity: 0; transform: translateY(6em) scaleY(0.55);}
        3% {opacity: 1;}
        11% {opacity: 1; transform: translateY(0);}
        15%, 100% {opacity: 0; transform: translateY(-0.4em) scaleY(0.3);}
    }
    @keyframes new-year-burst {
        0%, 11% {opacity: 0; transform: scale(0.12);}
        16% {opacity: 1; transform: scale(0.52);}
        34% {opacity: 0.9; transform: translateY(0.2em) scale(0.98);}
        59%, 100% {opacity: 0; transform: translateY(1.45em) scale(1.14);}
    }
    .new-year-motion-control {
        position: absolute;
        inset-inline-end: 0.8rem;
        bottom: 0.65rem;
        z-index: 1;
        display: flex;
        align-items: center;
        gap: 0.35rem;
        padding: 0.2rem 0.45rem;
        border-radius: 6px;
        background: #21182c;
        color: #f3eaf8;
        font-size: 0.75rem;
        cursor: pointer;
    }
    .new-year-motion-control input {margin: 0; accent-color: var(--new-year-gold);}
    .new-year-banner:has(.new-year-motion-control input:checked) .new-year-firework::before,
    .new-year-banner:has(.new-year-motion-control input:checked) .new-year-firework::after {
        animation-play-state: paused;
    }
    @media (max-width: 640px) {
        .new-year-banner {min-height: 9rem;}
        .new-year-fireworks {inset-inline-start: 46%;}
        .new-year-firework {font-size: 0.65rem;}
    }
    @media (prefers-reduced-motion: reduce) {
        .new-year-motion-control {display: none;}
        .new-year-firework::before {animation: none; opacity: 0.46;}
        .new-year-firework::after {animation: none; opacity: 0;}
    }
    .st-key-upload_database_card, .st-key-upload_files_card {
        background: #1b1728; border: 1px solid #40334e; border-radius: 16px;
    }
    [data-testid="stFileUploaderDropzone"] {
        background: #251e34; border: 1px dashed #69567b; border-radius: 12px;
    }
    .st-key-upload_database_card [data-testid="stFileUploaderDropzoneInstructions"] > div > span:last-child {
        display: none;
    }
    .st-key-upload_database_card [data-testid="stFileUploaderDropzoneInstructions"] > div::after {
        content: "XLSX, XLSM, CSV"; color: #a8b6c9; font-size: 0.875rem;
    }
    [data-testid="stMetricValue"] {font-size: 1.8rem;}
    [data-testid="stBaseButton-primary"] {
        background: var(--new-year-gold); color: #2a1931; border-color: var(--new-year-gold);
        border-radius: 10px; font-weight: 600;
    }
    [data-testid="stBaseButton-primary"] p {color: inherit;}
    [data-testid="stBaseButton-primary"]:not(:disabled):hover {
        background: #ffe7b6; color: #2a1931; border-color: #ffe7b6;
    }
    [data-testid="stBaseButton-primary"]:disabled {
        background: #251e34; border-color: #40334e; color: #aa9bb9;
    }
    [data-testid="stBaseButton-secondary"] {
        background: #2b223a; border-color: #5c486b; color: #f3eaf8; border-radius: 10px;
    }
    [data-testid="stBaseButton-secondary"]:not(:disabled):hover {
        border-color: var(--new-year-gold); color: var(--new-year-gold);
    }
    .result-overview {display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); align-items: start; gap: 16px; margin: 8px 0 12px;}
    .result-panel {min-width: 0; border: 1px solid #29374b; border-radius: 12px; overflow-x: auto; background: #111a27;}
    .result-panel h4 {font-size: 16px; margin: 0; padding: 12px 14px; background: #172334;}
    .result-table {border-collapse: collapse; width: 100%; font-size: 15px; line-height: 1.4;}
    .result-table th {padding: 9px 10px; color: #a6b7cc; font-size: 13px; text-align: left; font-weight: 600; background: #131e2c;}
    .result-table td {padding: 9px 10px; border-top: 1px solid #243247; vertical-align: top; overflow-wrap: anywhere;}
    .result-table .result-number {white-space: nowrap; overflow-wrap: normal; font-variant-numeric: tabular-nums;}
    .result-table .result-key {font-variant-numeric: tabular-nums;}
    .result-table .result-issue {overflow-wrap: normal;}
    .result-table .result-file {min-width: 120px;}
    .result-table .result-detail {min-width: 180px;}
    .result-difference + .result-difference {border-top: 1px solid #35445b; margin-top: 8px; padding-top: 8px;}
    .result-value {display: grid; grid-template-columns: 5rem minmax(0, 1fr); gap: 8px;}
    .result-value + .result-value {margin-top: 4px;}
    .result-value-label {color: #a6b7cc; font-size: 12px; padding-top: 2px;}
    .result-value-text {min-width: 0; overflow-wrap: anywhere; white-space: pre-wrap;}
    .result-table small {display: block; color: #a6b7cc; font-size: 12px;}
    .result-status {font-size: 12px; font-weight: 700; white-space: nowrap;}
    .result-status.pass {color: #5eead4;}
    .result-status.review {color: #fbbf24;}
    .result-status.error {color: #fda4af;}
    .result-note {padding: 10px 14px; margin: 0; color: #a6b7cc; font-size: 12px; line-height: 1.4;}
    @media (max-width: 1000px) {.result-overview {grid-template-columns: minmax(0, 1fr);}}
    @media (max-width: 600px) {
        .result-issues, .result-issues tbody {display: block;}
        .result-issues thead {display: none;}
        .result-issues tbody tr {display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); border-top: 1px solid #243247;}
        .result-issues td {display: block; min-width: 0; border: 0;}
        .result-issues td::before {content: attr(data-label); display: block; color: #a6b7cc; font-size: 12px; margin-bottom: 4px;}
        .result-issues .result-detail {grid-column: 1 / -1; min-width: 0;}
    }
</style>
""", unsafe_allow_html=True)


def result_overview_html(run, issue_limit=12):
    """A compact, escaped overview of every comparison and the first row issues."""
    multiple_databases = len(run.databases) > 1
    files, issues = [], []
    for index, result in enumerate(run.all_results, 1):
        database = result.database_source or run.database
        file_name = escape(result.source.path.name)
        if multiple_databases or index > len(run.results):
            file_name = f"<small>{escape(database.path.name)}</small>{file_name}"
        review_rows = sum(status != "MATCHED" for _, status, _, _ in result.records) + len(result.missing_rows)
        if result.error:
            state, label, matched, review = "error", "ERROR", "—", "—"
        else:
            state = "pass" if result.verdict in PASSED else "review"
            label = "MAPPED MATCH" if result.verdict == "MAPPED ROWS MATCH" else "MATCH" if state == "pass" else "REVIEW"
            matched, review = f"{result.count('MATCHED'):,}/{len(result.records):,}", f"{review_rows:,}"
        files.append(f'<tr><td class="result-number">{index}</td><td class="result-file">{file_name}</td>'
                     f'<td class="result-number">{matched}</td><td class="result-number">{review}</td>'
                     f'<td><span class="result-status {state}">{label}</span></td></tr>')
        if result.error:
            issues.append((index, "—", "—", "ERROR", result.error))
            continue
        differences = {}
        for number, _, _field, actual, expected in result.differences:
            differences.setdefault(number, []).append((actual, expected))
        key_position = result.headers.index(result.source.column)
        for number, status, _, values in result.records:
            if status != "MATCHED":
                issues.append((index, str(number), text(values[key_position]), status,
                               differences.get(number, [])))
        database_key = result.database_match_column or database.column
        key_position = result.database_headers.index(database_key) if result.missing_rows else None
        for number, values in result.missing_rows:
            issues.append((index, "—", text(values[key_position]), "MISSING FROM FILE", f"Database row {number}"))
        for label, columns in (("MISSING COLUMNS", result.missing_columns), ("EXTRA COLUMNS", result.extra_columns)):
            if columns:
                issues.append((index, "—", "—", label, ", ".join(columns)))
    visible = issues[:issue_limit]
    show_details = any(row[4] for row in visible)
    issue_rows = []
    for index, number, key, status, detail in visible:
        if isinstance(detail, list):
            detail_html = "".join(
                '<div class="result-difference">'
                '<div class="result-value"><span class="result-value-label">Your file</span>'
                f'<span class="result-value-text">{escape(comparison_text(actual))}</span></div>'
                '<div class="result-value"><span class="result-value-label">Database</span>'
                f'<span class="result-value-text">{escape(comparison_text(expected))}</span></div></div>'
                for actual, expected in detail)
        else:
            detail_html = escape(detail)
        issue_rows.append(f'<tr><td class="result-number" data-label="File #">{index}</td>'
                          f'<td class="result-number" data-label="Row">{number}</td>'
                          f'<td class="result-key" data-label="Lookup value">{escape(key) or "—"}</td>'
                          f'<td class="result-issue" data-label="Issue">{escape(status)}</td>'
                          + (f'<td class="result-detail" data-label="Details">{detail_html}</td>' if show_details else "") + "</tr>")
    issue_header = '<th>File #</th><th>Row</th><th>Lookup value</th><th>Issue</th>' + ('<th>Details</th>' if show_details else '')
    no_issues = ("No rows need review." if any(result.match_any_field and result.differences for result in run.all_results)
                 else "No issues in the compared fields.")
    issue_body = (f'<table class="result-table result-issues"><thead><tr>{issue_header}</tr></thead><tbody>{"".join(issue_rows)}</tbody></table>'
                  if issues else f'<p class="result-note">{no_issues}</p>')
    if len(visible) < len(issues):
        issue_body += (f'<p class="result-note">Showing {len(visible):,} of {len(issues):,} issue entries. '
                       'Full details are in the Excel report.</p>')
    return ('<div class="result-overview"><section class="result-panel"><h4>File overview</h4>'
            '<table class="result-table"><thead><tr><th>#</th><th>File</th><th>Matched</th><th>Review</th><th>Result</th></tr></thead>'
            f'<tbody>{"".join(files)}</tbody></table></section><section class="result-panel"><h4>Issues across files</h4>{issue_body}</section></div>')


def render_file_details(result, run, index):
    if result.skipped_database_rows:
        st.caption(f"Skipped {len(result.skipped_database_rows):,} database row(s) with blank {result.database_match_column} values. Source row numbers are listed in the Excel report.")
    st.caption(result.source.path.name)
    if run.options.manual:
        st.caption(f"Worksheet {result.source.sheet}, header row {result.source.header_row}")
    if result.database_source:
        st.caption(f"Database: {result.database_source.path.name} - {result.database_source.sheet}")
    if result.error:
        st.error(result.error)
        return
    issues_tab, rows_tab, fields_tab = st.tabs(["Issues", "Rows", "Fields checked"])
    with issues_tab:
        has_issues = False
        if result.missing_columns or result.extra_columns:
            has_issues = True
            st.warning(f"Missing columns: {', '.join(result.missing_columns) or 'None'}. Extra columns: {', '.join(result.extra_columns) or 'None'}.")
        if result.differences:
            has_issues = True
            st.dataframe([{"Row": number, "Field": name, "Your file": comparison_text(actual), "Database": comparison_text(expected)}
                          for number, database_row, name, actual, expected in result.differences[:PREVIEW_LIMIT]],
                         hide_index=True, width="stretch")
            if len(result.differences) > PREVIEW_LIMIT:
                st.caption(f"Showing {PREVIEW_LIMIT} of {len(result.differences):,} differences. Download the report for all details.")
        key_position = result.headers.index(result.source.column)
        unmatched = [{"Row": number, result.source.column: text(values[key_position]), "Issue": status}
                     for number, status, matches, values in result.records
                     if status in {"NOT FOUND", "BLANK KEY", "EXTRA ROW"}]
        if unmatched:
            has_issues = True
            st.dataframe(unmatched[:PREVIEW_LIMIT], hide_index=True, width="stretch")
            if len(unmatched) > PREVIEW_LIMIT:
                st.caption(f"Showing {PREVIEW_LIMIT} of {len(unmatched):,} row issues. Download the report for all details.")
        if result.missing_rows:
            has_issues = True
            st.caption(f"{len(result.missing_rows):,} database rows are missing from this file.")
            st.dataframe([{"Database row": number, **{header: text(value) for header, value in zip(result.database_headers, values)}}
                          for number, values in result.missing_rows[:PREVIEW_LIMIT]], hide_index=True, width="stretch")
        if not has_issues:
            st.caption("No issues found in the compared fields.")
    with rows_tab:
        choices = ["All rows", *dict.fromkeys(record[1] for record in result.records)]
        if any(record[1] != "MATCHED" for record in result.records):
            choices.insert(0, "Needs review")
        status = st.selectbox("Show rows", choices, key=f"result_filter_{index}")
        records = [record for record in result.records
                   if status == "All rows" or (status == "Needs review" and record[1] != "MATCHED") or record[1] == status]
        key_position = result.headers.index(result.source.column)
        rows = [{"Row": number, result.source.column: text(values[key_position]), "Result": row_status, "Database row": matches}
                for number, row_status, matches, values in records[:PREVIEW_LIMIT]]
        if result.cms_agent_names is not None:
            for row in rows:
                row["Matched CMS agent full name"] = result.cms_agent_names.get(row["Row"], "")
        if rows:
            st.dataframe(rows, hide_index=True, width="stretch")
        else:
            st.caption("No rows for this filter.")
        st.caption(f"Showing {len(rows):,} of {len(records):,} rows. Original columns are included in the Excel report.")
    with fields_tab:
        mapped = {item.file_column: item for item in result.mappings}
        coverage = []
        for name in result.headers:
            item = mapped.get(name)
            if name == result.flow_stage_column:
                coverage.append({"File column": name, "Database column": "", "Coverage": "FILE IDENTIFIER"})
            elif run.options.mapped_fields:
                coverage.append({"File column": name, "Database column": item.database_column if item else "",
                                 "Coverage": "CHECKED" if item else "NOT CHECKED"})
            else:
                equivalent = find_header(result.database_headers, name)
                coverage.append({"File column": name, "Database column": equivalent,
                                 "Coverage": "CHECKED" if equivalent else "EXTRA COLUMN"})
        if not result.source.has_headers:
            lookup_label = "Column B" if result.source.column == "CHCODE" else result.source.column
            st.caption(f"{lookup_label} was checked against {result.database_match_column}. Other columns are not checked.")
        else:
            st.caption("Results cover the compared fields. Unmapped campaign fields are not checked.")
            for header, reason in result.unchecked_reasons.items():
                st.caption(f"{header}: {reason}.")
            if any(is_customer_name_column(item.file_column) or is_customer_name_column(item.database_column)
                   for item in result.mappings):
                st.caption("Question marks are ignored when comparing customer names. Original names are kept in the report.")
                st.caption("The replacement character (�) matches Ñ/ñ at the same position in a customer name; other letters must match.")
            if ((not run.options.manual or result.source.mappings is None)
                    and is_hsbc_mobile_pair(result.headers, result.database_headers, result.source.column, result.database_match_column)):
                st.caption("Leading Mr./Ms., Mr. and Ms. titles are ignored in last names. The surname and suffixes are still checked; original values stay in the report.")
            if result.source.database_column:
                st.caption(f"All mapped fields are compared on the same database record using {result.source.column} → {result.database_match_column}.")
                if any(item.comparison == "Phone" for item in result.mappings):
                    st.caption("Phone values are checked against the detected database column, which may have an unexpected header. Review the field mappings below.")
            elif is_salad_ml_database(result.database_headers):
                st.caption("Identifiers, account number, financing number, customer name and email are checked on the same SALAD master list record. Staff assignments and last4 have no confirmed mapping and remain unchecked.")
            elif is_salad_endo_pair(result.headers, result.database_headers, result.source.column, result.database_match_column):
                st.caption("Account number, customer name and email are checked on the same SBF endorsement record (SALAD / PL). Agentcode and Collector staff assignments are not compared.")
            elif is_datagrid_pl_viber_blast(result.headers) and result.source.column.casefold() == "debtorid":
                st.caption("Debtorid is matched to DataGrid Debtor ID; FullName and Phone must match Name and Last Called No. on the same database row. Staff and campaign fields are not checked.")
            elif is_datagrid_balance_viber_blast(result.headers) and result.source.column.casefold() == "phone":
                if "level" in balance_viber_database_fields(result.database_headers):
                    st.caption("Phone is matched to DataGrid Phone; FullName, OB and Level must match Name, OB and Level on the same database row. Monthly, Terms and Promo have no confirmed calculation rule and remain unchecked.")
                else:
                    st.caption("Phone is matched to DataGrid Last Called No.; FullName and OB must match Name and Balance on the same database row. Level, Monthly, Terms and Promo have no confirmed database mapping or calculation rule and remain unchecked.")
            elif is_datagrid_viber_blast(result.headers) and result.source.column.casefold() == "phone":
                st.caption("Phone is matched to DataGrid Last Called No.; FullName must match Name on the same database row. CHCode and campaign amounts are not checked.")
            elif not result.flow_stage_column and phone_column(result.headers):
                st.caption("Phone numbers are compared with the database record for the same CHCODE.")
        st.caption(f"File identifier: {result.file_identifier}")
        st.dataframe(coverage, hide_index=True, width="stretch")


def render_results(run):
    results = run.all_results
    review_count = sum(result.verdict not in PASSED for result in results)
    matched = sum(result.count("MATCHED") for result in results)
    multiple_databases = len(run.databases) > 1
    if not run.options.manual:
        st.markdown('<style>.st-key-check_preparation {display: none;}</style>', unsafe_allow_html=True)
    heading, screenshot, download = st.columns([2, 1, 1], vertical_alignment="center")
    with heading:
        st.subheader("Check results")
    with screenshot:
        screenshot_view = st.toggle("Screenshot view", key="screenshot_view",
                                    help="Hide uploads and file details for a compact screenshot. Turn off to return to the full view.")
    if screenshot_view:
        st.markdown("""<style>
        .st-key-check_setup, .st-key-result_details, .st-key-result_divider {display: none !important;}
        [data-testid="stHeader"] {display: none !important;}
        .stMainBlockContainer {max-width: none !important; padding: .5rem 1rem 1rem !important;}
        .stMainBlockContainer > [data-testid="stVerticalBlock"] {gap: .6rem !important;}
        </style>""", unsafe_allow_html=True)
    with download:
        report_data = (lambda: run.report) if run.options.manual else run.report
        st.download_button("Download Excel report", data=report_data, file_name="CHCODE_check_report.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key="download_report", type="secondary", on_click="ignore", width="stretch")
    columns = st.columns(3)
    labels = (["Database comparisons", "Rows matching all", "Comparisons to review"] if multiple_databases
              else ["Files checked", "Rows matched", "Files to review"])
    if run.cms_results:
        labels = ["Comparisons", "Rows matching all databases" if multiple_databases else "Matches across checks",
                  "Comparisons to review"]
    for column, label, value in zip(columns, labels,
                                    [len(results), run.matched_in_all if multiple_databases else matched, review_count]):
        column.metric(label, f"{value:,}")
    for note in dict.fromkeys(note for result in results for note in result.validation_notes):
        if note.startswith("CIMB email check:"):
            st.info(note)
        elif "A full loan account number is required to pass." in note:
            st.warning(note)
        else:
            st.caption(note)
    st.markdown(result_overview_html(run), unsafe_allow_html=True)
    with st.container(key="result_details"):
        render_result_details(run)


def render_result_details(run):
    multiple_databases = len(run.databases) > 1
    results = run.all_results
    for index, result in enumerate(results):
        status = (("Rows matched" if result.match_any_field else "Mapped fields match") if result.verdict == "MAPPED ROWS MATCH" else
                  "Exact match" if result.verdict in PASSED else "File error" if result.error else "Review needed")
        stage = result.file_identifier
        label = f"{stage} · {status}"
        if multiple_databases or index >= len(run.results):
            label = f"{result.database_source.path.name} · {label}"
        if not result.error:
            label += f" · {result.count('MATCHED'):,}/{len(result.records):,} rows matched"
        with st.expander(label, expanded=False, icon=":material/check_circle:" if result.verdict in PASSED else ":material/error_outline:"):
            render_file_details(result, run, index)


def render_preparation(prepared, database_upload):
    if prepared and prepared.database_error:
        reset_results()
        st.error(f"Database: {database_upload.name}: {prepared.database_error}")
    elif prepared and prepared.database_info:
        info = prepared.database_info
        worksheet = f"{info.sheet}, " if info.sheet else ""
        st.caption(f"Database: {database_upload.name} - {worksheet}{info.column} header found on row {info.header_row}. Header rows are excluded from account checks.")

    if prepared and prepared.files:
        summary = []
        for item in prepared.files:
            info = item.inspection
            balance_fields = (balance_viber_database_fields(prepared.database_info.headers)
                              if info and prepared.database_info and is_datagrid_balance_viber_blast(info.headers)
                              else {})
            summary.append({
                "Database": database_upload.name,
                "File": item.source.upload.name,
                "Worksheet": item.source.sheet,
                "Header row": (str(info.header_row) if info and item.source.has_headers
                               else "No headers" if info else ""),
                "Lookup column": item.source.column if info else "",
                "Database lookup column": (item.source.database_column
                                           or (find_header(prepared.database_info.headers, balance_fields["phone"][0])
                                               if balance_fields
                                               else prepared.database.column)
                                           if info and prepared.database else ""),
                "Check": ("Identifier lookup" if info and not info.has_headers
                          else "Detected field mappings" if item.inferred
                          else "CIMB email, name and product (account not checked)" if info and prepared.database_info
                          and is_cimb_database(prepared.database_info.headers) and item.source.column.casefold() == "email"
                          else "CIMB account, email, name and product" if prepared.database_info and is_cimb_database(prepared.database_info.headers)
                          else "SALAD master list account details" if prepared.database_info and is_salad_ml_database(prepared.database_info.headers)
                          else "SALAD email account details" if info and is_datagrid_salad_email_blast(info.headers)
                          else "Account number, name and email" if info and prepared.database_info
                          and is_salad_endo_pair(info.headers, prepared.database_info.headers, item.source.column, prepared.database.column)
                          else "Viber debtor ID, phone and name" if info and is_datagrid_pl_viber_blast(info.headers)
                          else "Viber phone, name and balance" if balance_fields and "level" not in balance_fields
                          else "Viber phone, name, balance and level" if info and is_datagrid_balance_viber_blast(info.headers)
                          else "Viber phone and name" if info and is_datagrid_viber_blast(info.headers)
                          else "Phone by CHCODE" if info and info.has_headers
                          and not find_header(info.headers, "FLOW_STAGE") and phone_column(info.headers)
                          else "Mapped fields"),
                "Status": item.error or "Ready",
            })
        st.dataframe(summary, hide_index=True, width="stretch")
        for item in prepared.files:
            if item.note and not item.error:
                st.caption(f"{item.source.upload.name}: {item.note}")
            if item.mapping_evidence:
                with st.expander(f"Detected field mappings: {item.source.upload.name}"):
                    st.caption("These mappings use headers and matching values from the uploaded database. Results cover the mapped fields; other columns are not checked.")
                    st.dataframe(list(item.mapping_evidence), hide_index=True, width="stretch")
        file_errors = sum(bool(item.error) for item in prepared.files)
        if file_errors:
            st.warning(f"{file_errors} file(s) need attention. Details are shown above and included in the report.")
        if not prepared.database_error:
            ready_count = len(prepared.files) - file_errors
            st.caption(f"{ready_count} file(s) ready to check.")


def setup_widget(render, label, *args, key, **kwargs):
    # A hidden widget loses its widget key. Restore its saved value when it remounts.
    choices = st.session_state.setdefault("setup_choices", {})
    if key in choices and key not in st.session_state:
        st.session_state[key] = choices[key]
    value = render(label, *args, key=key, **kwargs)
    choices[key] = value
    return value


def select_automatic_sheets(uploads, role, metadata):
    occurrences = Counter()
    selected = []
    for upload in uploads:
        sheet = None
        fingerprint = upload.fingerprint
        if upload.name.lower().endswith((".xlsx", ".xlsm")) and not excel_password_required(upload):
            if fingerprint not in metadata:
                try:
                    metadata[fingerprint] = upload_sheets(upload)
                except Exception:
                    # Preparation reports the workbook read error alongside the upload.
                    pass
            sheets = metadata.get(fingerprint, ())
            if len(sheets) > 1:
                automatic_label = "Automatic"
                while automatic_label in sheets:
                    automatic_label += " (default)"
                key = f"{role}_worksheet_{fingerprint}_{occurrences[fingerprint]}"
                sheet = setup_widget(st.selectbox, f"Worksheet for {upload.name}", ("", *sheets), key=key,
                                     format_func=lambda name, label=automatic_label: name or label) or None
        selected.append(sheet)
        occurrences[fingerprint] += 1
    return tuple(selected)


def manual_sources(uploads, role, metadata):
    selected = []
    lookups = {}
    occurrences = Counter()
    for upload in uploads:
        fingerprint = upload.fingerprint
        key = f"manual_{role}_{fingerprint}_{occurrences[fingerprint]}"
        occurrences[fingerprint] += 1
        with st.container(border=True):
            st.text(upload.name)
            if excel_password_required(upload):
                st.caption("Unlock this workbook to see its worksheets.")
                continue
            try:
                if fingerprint not in metadata:
                    metadata[fingerprint] = upload_sheets(upload)
                sheets = metadata[fingerprint]
                if not sheets:
                    st.error("This workbook has no worksheets.")
                    continue
                sheet = sheets[0] if len(sheets) == 1 else setup_widget(
                    st.selectbox, f"Worksheet for {upload.name}", sheets, key=f"{key}_sheet", index=None,
                    placeholder="Choose a worksheet")
                if sheet is None:
                    continue
                header_row = setup_widget(st.number_input, f"Header row for {upload.name}", min_value=1,
                                          max_value=1_048_576, step=1, key=f"{key}_{sheet}_row",
                                          help="Enter the row that contains your column names.")
                inspection_key = (fingerprint, sheet, header_row)
                if inspection_key not in metadata:
                    metadata[inspection_key] = inspect_upload(upload, sheet, header_row=header_row)
                info = metadata[inspection_key]
            except Exception as error:
                st.error(f"Could not read {upload.name}. {error}")
                continue
            layout_key = f"{key}_{sheet}_{header_row}"
            lookup_key = f"{layout_key}_lookup"
            column = setup_widget(st.selectbox, f"{role.capitalize()} lookup column for {upload.name}", info.headers,
                                  key=lookup_key, index=None, placeholder="Choose a header")
            lookups.setdefault(info.headers, []).append((lookup_key, column))
            if column is not None:
                source = UploadedSource(upload, sheet, column, allow_unnamed_headers=True, header_row=header_row)
                selected.append((source, info, layout_key))
    return selected, lookups


def apply_lookup(keys, column):
    for key in keys:
        st.session_state[key] = column


def render_manual_preparation(database_uploads, file_uploads, metadata):
    if not database_uploads and not file_uploads:
        return []
    st.caption("Choose the worksheet and lookup column for each upload. The checker selects comparison fields automatically.")
    left, right = st.columns(2)
    with left:
        databases, _ = manual_sources(database_uploads, "database", metadata)
    with right:
        files, lookups = manual_sources(file_uploads, "file", metadata)
        for group in lookups.values():
            chosen = {column for _, column in group if column is not None}
            empty = [key for key, column in group if column is None]
            if empty and len(chosen) == 1:
                column, = chosen
                count = len(empty)
                st.button(f"Apply {column} to {count} more {'file' if count == 1 else 'files'} with matching headers",
                          key=f"apply_{group[0][0]}", on_click=apply_lookup, args=(empty, column))
    if not database_uploads or not file_uploads:
        return []
    if len(databases) != len(database_uploads) or len(files) != len(file_uploads):
        return []

    preparations = []
    complete = True
    for database, database_info, database_key in databases:
        prepared_files = []
        for source, info, file_key in files:
            pair_key = f"{database_key}_{database_info.headers.index(database.column)}_{file_key}_{info.headers.index(source.column)}"
            mappings = None
            with st.expander(f"Comparison fields for {source.upload.name} against {database.upload.name}"):
                if setup_widget(st.checkbox, "Choose comparison fields manually", key=f"{pair_key}_custom"):
                    custom = [ColumnMapping(source.column, database.column)]
                    fields = setup_widget(st.multiselect, "File columns to compare",
                                          [header for header in info.headers if header != source.column],
                                          key=f"{pair_key}_fields")
                    for field in fields:
                        database_field = setup_widget(st.selectbox, f"Database column for {field}", database_info.headers,
                                                      key=f"{pair_key}_{field}_mapping", index=None,
                                                      placeholder="Choose a header")
                        if database_field is None:
                            complete = False
                        else:
                            custom.append(ColumnMapping(field, database_field))
                    mappings = tuple(custom)
                else:
                    suggestions = suggest_manual_mappings(info.headers, database_info.headers,
                                                          source.column, database.column)[1:]
                    if suggestions:
                        st.text("\n".join(f"{item.file_column} → {item.database_column}" for item in suggestions))
                    else:
                        st.caption("Only the selected lookup will be checked.")
            mapped_source = replace(source, mappings=mappings, database_column=database.column)
            prepared_files.append(PreparedUpload(mapped_source, info))
        preparations.append(PreparedCheck(database, database_info, tuple(prepared_files)))
    if not complete:
        st.caption("Choose a database column for every additional field to enable the check.")
        return []
    return preparations


def detect_automatic_layout(databases, files, database_sheets, file_sheets):
    with st.spinner("Detecting worksheets, headers, and lookup columns..."):
        prepared = [prepare_uploaded_check(database, files, database_sheet=sheet, file_sheets=file_sheets,
                                           retain_database=len(databases) == 1)
                    for database, sheet in zip(databases, database_sheets)]
    st.session_state.preparation = prepared
    return prepared


def detect_cms_layout(files, file_sheets, signature):
    cms_files = prepare_cms_files(files, file_sheets=file_sheets)
    st.session_state.cms_files = cms_files
    st.session_state.cms_detection_signature = signature
    return cms_files


def main():
    st.set_page_config(page_title="File Checker", page_icon=":material/fact_check:", layout="wide", initial_sidebar_state="collapsed")
    apply_style()
    with st.container(key="check_setup"):
        st.markdown("""
<header class="new-year-banner">
    <div class="new-year-title">
        <p class="new-year-greeting">Happy New Year 2027</p>
        <h1>File checker</h1>
    </div>
    <div class="new-year-fireworks" aria-hidden="true">
        <span class="new-year-firework"></span>
        <span class="new-year-firework"></span>
        <span class="new-year-firework"></span>
    </div>
    <label class="new-year-motion-control"><input type="checkbox">Pause fireworks</label>
</header>
""", unsafe_allow_html=True)
        manual = st.radio("Check mode", ("Automatic", "Manual"), horizontal=True, key="check_mode") == "Manual"
        epoch = st.session_state.get("upload_epoch", 0)
        left, right = st.columns(2)
        with left:
            with st.container(border=True, key="upload_database_card"):
                st.subheader("1. Add your databases")
                database_files = st.file_uploader("Database files", type=["xlsx", "xlsm", "csv"], accept_multiple_files=True,
                                                 key=f"database_upload_{epoch}", label_visibility="collapsed")
        with right:
            with st.container(border=True, key="upload_files_card"):
                st.subheader("2. Add files to check")
                uploaded_files = st.file_uploader("Files to check", type=["xlsx", "xlsm", "csv"], accept_multiple_files=True,
                                                  key=f"files_upload_{epoch}", max_upload_size=200,
                                                  label_visibility="collapsed")
        with st.container(horizontal=True, horizontal_alignment="right", key="upload_actions"):
            st.button("Clear files", key="clear_files", on_click=clear_files, icon=":material/delete_sweep:",
                      disabled=not (database_files or uploaded_files),
                      help="Remove all uploaded databases, files to check, and their results.")
        # Accept a single file object as well as Streamlit's multiple-upload list.
        if database_files is None:
            database_files = []
        elif not isinstance(database_files, (list, tuple)):
            database_files = [database_files]
        database_uploads = read_uploads(database_files, "database_upload_bytes")
        file_uploads = read_uploads(uploaded_files, "campaign_upload_bytes")
        database_count = len(database_uploads)
        unlocked = st.session_state.get("unlocked_workbooks", {})
        source_uploads = database_uploads + file_uploads
        readable = [unlocked.get(upload.fingerprint, upload) for upload in source_uploads]
        database_fingerprints = tuple(upload.fingerprint for upload in readable[:database_count])
        file_fingerprints = tuple(upload.fingerprint for upload in readable[database_count:])
        upload_signature = (database_fingerprints, file_fingerprints)
        if st.session_state.get("setup_upload_signature") != upload_signature:
            if st.session_state.get("setup_upload_signature", ((), ()))[1] != file_fingerprints:
                st.session_state.pop("cms_detection_signature", None)
                st.session_state.pop("cms_files", None)
            active = set(database_fingerprints + file_fingerprints)
            st.session_state.upload_inspections = {
                key: value for key, value in st.session_state.get("upload_inspections", {}).items()
                if (key[0] if isinstance(key, tuple) else key) in active
            }
            st.session_state.setup_choices = {
                key: value for key, value in st.session_state.get("setup_choices", {}).items()
                if any(fingerprint in key for fingerprint in active)
            }
            st.session_state.pop("preparation", None)
            st.session_state.setup_upload_signature = upload_signature
        metadata = st.session_state.setdefault("upload_inspections", {})
        if manual:
            st.session_state.defer_automatic_detection = True
            cached = st.session_state.get("preparation", ())
            if any(check.database_table is not None for check in cached):
                st.session_state.preparation = [replace(check, database_table=None) for check in cached]
        defer = st.session_state.get("defer_automatic_detection", False)
        cms_files = ()
        cms_pending = False
        cms_signature = None
        database_sheets = file_sheets = ()
        if not manual:
            left, right = st.columns(2)
            with left:
                database_sheets = select_automatic_sheets(readable[:database_count], "database", metadata)
            with right:
                file_sheets = select_automatic_sheets(readable[database_count:], "file", metadata)
            cms_signature = (AUTO_DETECTION_VERSION, file_fingerprints, file_sheets)
            if st.session_state.get("cms_detection_signature") == cms_signature:
                cms_files = st.session_state.cms_files
            elif defer:
                cms_pending = any(not excel_password_required(upload) for upload in readable[database_count:])
            else:
                cms_files = detect_cms_layout(readable[database_count:], file_sheets, cms_signature)
        saved_cms = saved_cms_reference() if cms_files else None
        if saved_cms:
            st.session_state.cms_reference_fingerprint = saved_cms.fingerprint
        elif not (manual or cms_pending):
            st.session_state.pop("cms_reference_fingerprint", None)
        uploads = prompt_for_workbook_passwords(source_uploads + ([saved_cms] if saved_cms else []),
                                               keep_unlocked=st.session_state.get("cms_reference_fingerprint"))
        cms_reference = uploads.pop() if saved_cms else None
        cms_ready = cms_reference is not None and not excel_password_required(cms_reference)
        database_uploads, file_uploads = uploads[:database_count], uploads[database_count:]
        automatic_settings = (AUTO_DETECTION_VERSION, upload_signature, database_sheets, file_sheets)
        if not manual and st.session_state.get("automatic_settings") != automatic_settings:
            st.session_state.pop("preparation", None)
            st.session_state.automatic_settings = automatic_settings
        current_inputs = (manual, automatic_settings, cms_reference.fingerprint if cms_reference else None)
        if st.session_state.get("input_signature") != current_inputs:
            reset_results()
            st.session_state.input_signature = current_inputs

        preparations = []
        automatic_pending = False
        if not manual and database_uploads and file_uploads:
            if "preparation" in st.session_state:
                preparations = st.session_state.preparation
            elif defer:
                automatic_pending = not any(excel_password_required(upload) for upload in database_uploads)
            else:
                preparations = detect_automatic_layout(database_uploads, file_uploads, database_sheets, file_sheets)

        preview = False
        with st.container(key="check_preparation"):
            if manual:
                preparations = render_manual_preparation(database_uploads, file_uploads, metadata)
            else:
                for database_upload, prepared in zip(database_uploads, preparations):
                    render_preparation(prepared, database_upload)
                if automatic_pending or cms_pending:
                    preview = st.button("Preview detection", key="preview_detection")
            if cms_files:
                if not saved_cms:
                    st.warning("The CMS agent reference is unavailable.")
                elif cms_ready:
                    st.caption(f"CMS agent reference unlocked. {len(cms_files)} file(s) have a CMS check.")
            if not manual and not database_uploads and not cms_files:
                st.caption("Add a database and your files to get started. Excel and CSV are supported.")
            elif not manual and not database_uploads and len(cms_files) < len(file_uploads):
                st.caption("Add a database to check files without a CMS header.")
            elif not manual and database_uploads and not file_uploads:
                st.caption("Add at least one file to check.")

        ready = (bool(preparations and all(item.database and not item.database_error for item in preparations))
                 or automatic_pending or (not database_uploads and bool(cms_pending or (cms_ready and cms_files))))
        options = Options(mapped_fields=True, manual=True) if manual else AUTOMATIC_OPTIONS
        signature = tuple(configuration_signature(check.database, [item.source for item in check.files], options)
                          for check in preparations) if ready else None
        if st.session_state.get("check_run") and st.session_state.get("check_signature") != signature:
            reset_results()
        check_clicked = st.button("3. Check files", type="primary", key="run_check", disabled=not ready, width="stretch") and ready
        if preview or (check_clicked and (automatic_pending or cms_pending)):
            if automatic_pending:
                preparations = detect_automatic_layout(database_uploads, file_uploads, database_sheets, file_sheets)
            if cms_pending:
                cms_files = detect_cms_layout(file_uploads, file_sheets, cms_signature)
            if (preview or any(check.database_error for check in preparations)
                    or (cms_pending and (not preparations or (cms_files and saved_cms_reference())))):
                st.rerun()
            signature = tuple(configuration_signature(check.database, [item.source for item in check.files], options)
                              for check in preparations)
        if check_clicked:
            reset_results()
            progress = st.progress(0, text="Reading your database...")

            def update(index, total, result):
                progress.progress(index / total, text=f"Checking file {index} of {total}...")

            try:
                with st.spinner("Checking your files..."):
                    st.session_state.check_run = run_prepared_checks(
                        preparations, update, options=options, cms_reference=cms_reference, cms_files=cms_files,
                        defer_report=manual)
                    st.session_state.check_signature = signature
            except Exception as error:
                st.error(f"Unable to complete the check: {error}")
            finally:
                if any(check.database_table is not None for check in preparations):
                    st.session_state.preparation = [replace(check, database_table=None) for check in preparations]
                progress.empty()
    if st.session_state.get("check_run"):
        with st.container(key="result_divider"):
            st.divider()
        render_results(st.session_state.check_run)


if __name__ == "__main__":
    main()
