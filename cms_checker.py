"""Match a blast's CMS column against the tagging-agent roster."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from unicodedata import normalize as normalize_unicode

from openpyxl.utils import get_column_letter

from checker import ColumnMapping, FileResult, LookupMatch, Source, Table, read_table, sheet_names


CMS_NAME_HEADER = "Agent full name"
CMS_TAG_HEADER = "CMS tag"
CMS_LOOKUP = "CMS tag or agent full name"


class CmsWorksheetError(ValueError):
    """A blast has multiple worksheets with CMS headers."""


@dataclass(frozen=True)
class _Agent:
    source_row: int
    full_name: str
    normalized_name: str
    original_name: str
    original_tag: object


@dataclass(frozen=True)
class CmsRoster:
    source: Source
    headers: tuple[str, ...]
    by_tag: dict[str, list[_Agent]]
    by_name: dict[str, list[_Agent]]


def _lookup_text(value) -> str:
    if value is None:
        return ""
    return " ".join(normalize_unicode("NFKC", str(value)).casefold().split())


def _name_keys(value: str) -> tuple[str, str]:
    name = value.replace(".", "")
    surname, comma, given_names = name.partition(",")
    written = _lookup_text(name.replace(",", " "))
    given_first = _lookup_text(f"{given_names} {surname}".replace(",", " ")) if comma else written
    return given_first, written


def read_cms_roster(path: Path) -> CmsRoster:
    sheets = sheet_names(path)
    if len(sheets) != 1:
        raise ValueError("The CMS roster must contain one worksheet.")
    table = read_table(path, sheets[0], has_headers=False, allow_single_column=True)
    raw_headers = tuple(str(value).strip() if value is not None else "" for value in table.rows[0][1])
    headers = tuple(_lookup_text(header) for header in raw_headers)
    if len(headers) != 2 or set(headers) != {CMS_NAME_HEADER.casefold(), CMS_TAG_HEADER.casefold()}:
        raise ValueError("The CMS roster must have an Agent full name and a CMS tag column.")
    name_position = headers.index(CMS_NAME_HEADER.casefold())
    tag_position = headers.index(CMS_TAG_HEADER.casefold())
    by_name: dict[str, list[_Agent]] = {}
    by_tag: dict[str, list[_Agent]] = {}
    for number, values in table.rows[1:]:
        tag = _lookup_text(values[tag_position])
        name = values[name_position]
        if not tag or not isinstance(name, str) or not _lookup_text(name):
            raise ValueError(f"CMS roster row {number} requires an agent full name and a CMS tag.")
        normalized_name, written = _name_keys(name)
        if not normalized_name:
            raise ValueError(f"CMS roster row {number} requires a valid agent full name.")
        agent = _Agent(number, name.strip(), normalized_name, name, values[tag_position])
        by_tag.setdefault(tag, []).append(agent)
        for key in dict.fromkeys((normalized_name, written)):
            by_name.setdefault(key, []).append(agent)
    if not by_tag:
        raise ValueError("The CMS roster has no agent rows.")
    return CmsRoster(Source(path, table.sheet, CMS_LOOKUP), raw_headers, by_tag, by_name)


def _cms_column(headers: list[str]) -> str:
    return next((header for header in headers if _lookup_text(header) == "cms"), "")


def _first_row_cms_table(path: Path, sheet: str) -> Table | None:
    """Read an explicit CMS header even when a later value looks like a header."""
    try:
        raw = read_table(path, sheet, has_headers=False, allow_single_column=True)
    except ValueError:
        return None
    header_number, values = raw.rows[0]
    labels = [str(value).strip() if value is not None else "" for value in values]
    if not _cms_column(labels):
        return None
    headers = []
    used: set[str] = set()
    for position, label in enumerate(labels, 1):
        base = label or f"Unnamed column {get_column_letter(position)}"
        candidate = base
        occurrence = 2
        while candidate.casefold() in used:
            candidate = f"{base} [{occurrence}]"
            occurrence += 1
        headers.append(candidate)
        used.add(candidate.casefold())
    return Table(path, raw.sheet, headers, raw.rows[1:], header_row=header_number)


def find_cms_table(path: Path, worksheet: str | None = None) -> Table | None:
    found = None
    for sheet in (worksheet,) if worksheet is not None else sheet_names(path):
        try:
            probe = read_table(path, sheet, headers_only=True)
        except ValueError:
            probe = None
        table = _first_row_cms_table(path, sheet) if probe is None or probe.header_row != 1 else None
        if table is None and probe is not None and _cms_column(probe.headers):
            table = read_table(path, sheet, allow_unnamed_headers=True)
        if table is not None:
            if found is not None:
                raise CmsWorksheetError("More than one worksheet has a CMS header. Select the intended worksheet.")
            found = table
    return found


def check_cms_table(roster: CmsRoster, target: Table) -> FileResult:
    column = _cms_column(target.headers)
    if not column:
        raise ValueError("The blast has no CMS header.")
    position = target.headers.index(column)
    result = FileResult(Source(target.path, target.sheet, column), target.headers, [],
                        database_headers=list(roster.headers), comparison_mode="Uploaded rows",
                        mappings=[ColumnMapping(column, CMS_LOOKUP)],
                        ignored_columns=[header for header in target.headers if header != column],
                        database_match_column=CMS_LOOKUP, database_source=roster.source,
                        validation_notes=["CMS is checked against the roster's agent tags and full names."],
                        cms_agent_names={})
    for number, values in target.rows:
        value = values[position]
        tag = _lookup_text(value)
        tagged = {agent.source_row: agent for agent in roster.by_tag.get(tag, [])}
        matched = tagged.copy()
        if tag:
            for key in dict.fromkeys(_name_keys(str(value))):
                matched.update((agent.source_row, agent) for agent in roster.by_name.get(key, []))
        if len({agent.normalized_name for agent in matched.values()}) > 1:
            raise ValueError(f"CMS value on source row {number} matches multiple agent names. Check the CMS roster.")
        if matched:
            status = "MATCHED"
            result.cms_agent_names[number] = matched[min(matched)].full_name
        else:
            status = "NOT FOUND" if tag else "BLANK KEY"
        matched_rows = sorted(matched)
        row_refs = ", ".join(str(row) for row in matched_rows)
        result.records.append((number, status, row_refs, values))
        for row in matched_rows:
            agent = matched[row]
            matched_tag = row in tagged
            result.lookup_matches.append(LookupMatch(
                number, row, value, agent.original_tag if matched_tag else agent.original_name,
                status, CMS_TAG_HEADER if matched_tag else CMS_NAME_HEADER))
    return result
