"""Conservative, local schema inference for unfamiliar account exports.

Identifiers establish identity first. Other fields are inferred only from the
same identified rows; a value appearing elsewhere in the database is no proof.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

from checker import ColumnMapping, Options, Table, compare_value, is_customer_name_column, normalize, phone_column

NON_KEY_FIELDS = {"no", "number", "batchno", "serviceno", "statuscode", "collector", "email", "emailaddress",
                  "row", "rownumber", "index", "sequence", "seq", "count", "serial", "serialno",
                  "accounttype", "accountstatus", "accountbalance", "accountname", "accountcategory",
                  "firstname", "agentcode", "flowstage", "ob", "monthly", "terms", "promo", "level",
                  "levelendo", "status", "amount"}
ASSIGNMENT_FIELDS = {"fullname": "Name", "lastname": "Account No.", "phone": "Email"}


def _non_key(header: str) -> bool:
    name = token(header)
    return (is_customer_name_column(header) or bool(phone_column([header])) or name in NON_KEY_FIELDS
            or name.endswith(("name", "type", "status", "balance", "amount", "date", "category"))
            or name.startswith(("staff", "agent", "collector")))


def token(header: str) -> str:
    return re.sub(r"[^a-z0-9]", "", header.casefold())


def is_assignment_template(headers) -> bool:
    """Staff CHCode/FirstName fields distinguish these from account CHCODEs."""
    names = {token(header) for header in headers}
    return ({"fullname", "firstname", "lastname", "phone", "chcode", "ob", "monthly",
             "terms", "promo", "level"}.issubset(names) and "debtorid" not in names)


def key_group(header: str) -> str:
    name = token(header)
    if name.endswith("identifier"):
        name = name.removesuffix("identifier") + "id"
    if name in {"debtor", "debtorid", "debtoruid"}:
        return "debtor"
    if name in {"customerid", "clientid", "customerkey", "clientkey"}:
        return "customer"
    if name in {"accountno", "accountnumber", "accountid", "caseaccountno"}:
        return "account"
    if name in {"chcode", "primarykey", "indexoneuid", "oldic"}:
        return "chcode"
    return name


def _identifier(header: str) -> bool:
    name = token(header)
    return (not _non_key(header)
            and (name in {"id", "uid", "key", "ref", "debtor", "oldic", "newic", "financingcardno"}
                 or key_group(header) == "account"
                 or any(part in name for part in ("reference", "primarykey", "chcode"))
                 or name.endswith(("id", "uid", "key", "code", "number", "identifier"))))


def has_identifier_header(headers) -> bool:
    return any(_identifier(header) for header in headers)


def database_key_candidates(table: Table) -> list[str]:
    """Lookup choices need unique populated identifiers; blank IDs are excluded."""
    result = []
    for index, header in enumerate(table.headers):
        if not _identifier(header):
            continue
        values = [normalize(row[index], Options()) for _, row in table.rows]
        populated = [value for value in values if value]
        if populated and len(set(populated)) == len(populated):
            result.append(header)
    return sorted(result, key=lambda header: (
        {"debtor": 0, "customer": 1, "account": 2, "chcode": 3}.get(key_group(header), 4),
        table.headers.index(header)))


@dataclass(frozen=True)
class InferredLayout:
    file_key: str
    database_key: str
    mappings: tuple[ColumnMapping, ...]
    evidence: tuple[dict, ...]
    note: str


@dataclass
class _Key:
    file_column: str
    database_column: str
    aligned: dict[int, tuple[int, tuple]]
    hits: int
    populated: int
    related: bool


def _source_key(header: str) -> bool:
    return not _non_key(header)


def _equivalent_rows(left: _Key, right: _Key) -> bool:
    common = left.aligned.keys() & right.aligned.keys()
    return bool(common) and all(left.aligned[row][0] == right.aligned[row][0] for row in common)


def _semantic_target(header: str, database_headers: list[str]) -> str:
    name = token(header)
    groups = (
        {"fullname", "name", "chname", "customername", "clientname", "debtorname", "casecustomername"},
        {"phone", "mobile", "mobilephone", "mobilenumber", "phonenumber", "lastcalledno", "contactnumber"},
        {"email", "emailaddress", "casecustomeremail"},
        {"accountnumber", "accountno", "accountid", "caseaccountno"},
    )
    same = next((value for value in database_headers if token(value) == name), "")
    if same:
        return same
    for group in groups:
        if name in group:
            return next((value for value in database_headers if token(value) in group), "")
    return ""


def infer_headerless_lookup(target: Table, database: Table, default_key: str) -> InferredLayout | None:
    """Select a column pair by distinct ID hits, preserving the original rows."""
    options = Options()
    database_columns = [default_key, *(header for header in database_key_candidates(database) if header != default_key)]
    blast_columns = [
        [(number, normalize(row[position], options)) for number, row in target.rows]
        for position in range(len(target.headers))
    ]
    # Prefer column B when it and another column identify the same records.
    file_positions = sorted(range(len(target.headers)), key=lambda pos: pos != 1)
    best_score = 0
    best = []
    for column in database_columns:
        position = database.headers.index(column)
        lookup = {}
        for number, row in database.rows:
            if key := normalize(row[position], options):
                lookup.setdefault(key, []).append(number)
        for file_pos in file_positions:
            values = blast_columns[file_pos]
            hits = {value for _, value in values if value in lookup}
            if not hits or len(hits) < best_score:
                continue
            if len(hits) > best_score:
                best_score = len(hits)
                best.clear()
            aligned = {number: lookup[value] for number, value in values if value in hits}
            best.append((file_pos, column, aligned))
    if not best:
        return None

    from openpyxl.utils import get_column_letter
    file_pos, database_key, matched = best[0]
    label = f"Column {get_column_letter(file_pos + 1)}"
    for other_pos, other_key, other_matches in best[1:]:
        if other_matches != matched:
            other_label = f"Column {get_column_letter(other_pos + 1)}"
            raise ValueError(f"Ambiguous identifier matches: {label} / {database_key} and "
                             f"{other_label} / {other_key} point to different records.")
    file_key = target.headers[file_pos]
    evidence = {"File column": label, "Database column": database_key, "Comparison": "Text",
                "Evidence": f"{best_score:,} distinct matching IDs and {len(matched):,} of {len(target.rows):,} rows found"}
    note = f"No headers detected. Row 1 is included and {label} is matched to {database_key}."
    return InferredLayout(file_key, database_key, (ColumnMapping(file_key, database_key),), (evidence,), note)


def infer_layout(target: Table, database: Table) -> InferredLayout:
    """Return one whole-file lookup and mappings, or explain unsafe ambiguity."""
    db_keys = database_key_candidates(database)
    candidates = []
    partial_candidates = []
    sparse_candidates = []
    options = Options()
    assignment = is_assignment_template(target.headers)
    established_assignment = assignment and all(
        any(token(header) == token(expected) for header in database.headers)
        for expected in (*ASSIGNMENT_FIELDS.values(), "Debtor ID"))
    unnamed = [header for header in target.headers if token(header).startswith("unnamedcolumn")]
    for database_column in db_keys:
        db_pos = database.headers.index(database_column)
        lookup = {key: (number, values) for number, values in database.rows
                  if (key := normalize(values[db_pos], options))}
        for file_pos, file_column in enumerate(target.headers):
            if not _source_key(file_column):
                continue
            values = [(number, normalize(row[file_pos], options)) for number, row in target.rows]
            populated = [value for _, value in values if value]
            distinct = set(populated)
            related = (key_group(file_column) == key_group(database_column)
                       or (established_assignment and key_group(database_column) == "debtor"
                           and unnamed == [file_column]))
            if assignment and token(file_column) in {"chcode", "firstname"}:
                continue
            hits = distinct & lookup.keys()
            if not related and not hits:
                continue
            sparse = not related and (len(hits) < 3 or len(distinct) * 2 < len(populated))
            partial = not related and (sparse or len(hits) / len(distinct) < 0.8)
            if partial and not _identifier(file_column):
                continue
            aligned = {number: lookup[value] for number, value in values if value in lookup}
            candidate = _Key(file_column, database_column, aligned, len(aligned), len(populated), related)
            if sparse:
                sparse_candidates.append((len(hits), candidate))
            elif partial:
                partial_candidates.append(candidate)
            else:
                candidates.append(candidate)
    if not assignment:
        same_identifier = [candidate for candidate in candidates if candidate.related]
        if same_identifier and not any(candidate.hits for candidate in same_identifier):
            # A different identifier needs strong overlap to override an alias with no hits.
            supported = [candidate for candidate in candidates
                         if candidate.hits and _identifier(candidate.file_column)]
            candidates = supported or candidates
    # Established lookups and stronger overlap take precedence. A single hit
    # on an identifier column can support a check when the evidence is clear.
    using_partial = not candidates
    if using_partial:
        candidates = partial_candidates
        if not candidates and sparse_candidates:
            best_score = max(score for score, _ in sparse_candidates)
            candidates = [candidate for score, candidate in sparse_candidates if score == best_score]
    if not candidates:
        raise ValueError("No reliable identifier match was found. Use a database with matching debtor, customer, or account IDs; names, staff codes, and repeated values cannot establish identity.")
    candidates.sort(key=lambda candidate: (
        -int(candidate.related), -candidate.hits / max(1, candidate.populated),
        db_keys.index(candidate.database_column), target.headers.index(candidate.file_column)))
    selected = candidates[0]
    for other in candidates[1:]:
        both_have_high_overlap = (other.hits >= 3 and selected.hits >= 3
                                  and other.hits / max(1, other.populated) >= 0.8
                                  and selected.hits / max(1, selected.populated) >= 0.8)
        if (using_partial or both_have_high_overlap) and not _equivalent_rows(selected, other):
            raise ValueError(f"Ambiguous identifier matches: {selected.file_column} / {selected.database_column} and {other.file_column} / {other.database_column} point to different records. Supply a file with one consistent account identifier.")
    mappings = [ColumnMapping(selected.file_column, selected.database_column)]
    evidence = [{"File column": selected.file_column, "Database column": selected.database_column,
                 "Comparison": "Text", "Evidence": f"Lookup: {selected.hits:,} of {len(target.rows):,} rows found; populated database IDs are unique; blank IDs are excluded"}]
    fields, field_evidence, warnings = _infer_fields(target, database, selected.aligned, {selected.file_column},
                                                     assignment=assignment, established_assignment=established_assignment)
    mappings.extend(fields)
    evidence.extend(field_evidence)
    if len(mappings) == 1:
        warnings.append("Only the identifier could be checked; other fields remain unchecked")
    note = (f"Detected lookup {selected.file_column} to {selected.database_column}; "
            f"{selected.hits:,} of {len(target.rows):,} rows found. " + "; ".join(warnings))
    return InferredLayout(selected.file_column, selected.database_column, tuple(mappings), tuple(evidence), note.rstrip(". ;"))


def infer_additional_fields(target: Table, database: Table, file_key: str, database_key: str,
                            mappings: list[ColumnMapping]) -> tuple[list[ColumnMapping], list[dict]]:
    """Look for value-supported mappings without changing the selected account lookup."""
    excluded = {item.file_column for item in mappings}
    if all(header in excluded or token(header) == "flowstage" for header in target.headers):
        return [], []
    options = Options()
    db_pos = database.headers.index(database_key)
    file_pos = target.headers.index(file_key)
    lookup = {}
    duplicate = set()
    for number, row in database.rows:
        if key := normalize(row[db_pos], options):
            if key in lookup:
                duplicate.add(key)
            lookup[key] = number, row
    for key in duplicate:
        del lookup[key]
    aligned = {number: lookup[key] for number, row in target.rows
               if (key := normalize(row[file_pos], options)) in lookup}
    if not aligned:
        return [], []
    fields, evidence, _ = _infer_fields(target, database, aligned, excluded, value_evidence_only=True)
    return fields, evidence


def _infer_fields(target: Table, database: Table, aligned: dict[int, tuple[int, tuple]],
                  excluded: set[str], *, value_evidence_only: bool = False, assignment: bool = False,
                  established_assignment: bool = False) -> tuple[list[ColumnMapping], list[dict], list[str]]:
    options = Options()
    mappings = []
    evidence = []
    warnings = []
    aligned_rows = [(row, aligned[number][1]) for number, row in target.rows if number in aligned]
    total = len(aligned)
    minimum_matches = (4 * total + 4) // 5
    name_columns = [is_customer_name_column(header) for header in database.headers]
    for file_pos, file_column in enumerate(target.headers):
        if file_column in excluded or token(file_column) == "flowstage":
            continue
        if assignment and token(file_column) in {"firstname", "chcode", "ob", "monthly", "terms", "promo", "level"}:
            continue
        established = ASSIGNMENT_FIELDS.get(token(file_column)) if established_assignment else None
        semantic = (next((header for header in database.headers if token(header) == token(established)), "")
                    if established else _semantic_target(file_column, database.headers))
        # Preserve header-established fields even when every uploaded value is wrong.
        # A stronger same-record value match can reveal misleading source headers.
        comparison = "Phone" if phone_column([file_column]) else "Text"
        scored = []
        if not established and total >= 3:
            populated = [(row[file_pos], expected) for row, expected in aligned_rows
                         if normalize(row[file_pos], options)]
            # Use the full aligned row count so blanks cannot inflate the score.
            allowed_misses = len(populated) - minimum_matches
            if allowed_misses >= 0:
                source_values = {}
                for db_pos, database_column in enumerate(database.headers):
                    customer_name = name_columns[db_pos]
                    if customer_name not in source_values:
                        source_values[customer_name] = [compare_value(value, comparison, options,
                                                                      customer_name=customer_name)
                                                        for value, _ in populated]
                    matches = misses = 0
                    distinct = set()
                    for actual, (_, expected_row) in zip(source_values[customer_name], populated):
                        expected = expected_row[db_pos]
                        expected_text = normalize(expected, options)
                        if expected_text:
                            compared = (compare_value(expected, comparison, options, customer_name=customer_name)
                                        if comparison != "Text" or customer_name else expected_text)
                            if actual == compared:
                                matches += 1
                                distinct.add(actual)
                                continue
                        misses += 1
                        if misses > allowed_misses:
                            break
                    if matches >= minimum_matches and len(distinct) >= 3:
                        scored.append((matches / total, database_column, matches, total))
        scored.sort(key=lambda item: (-item[0], item[1] != semantic,
                                      {"accountno": 0, "name": 1, "email": 2}.get(token(item[1]), 3),
                                      database.headers.index(item[1])))
        chosen = semantic if established else scored[0][1] if scored else semantic
        if not chosen or (value_evidence_only and not scored):
            continue
        if established:
            rule = "Established staff-assignment template field; every value is checked on the same debtor record"
        elif scored:
            tied = [item[1] for item in scored if item[0] == scored[0][0]]
            chosen_pos = database.headers.index(chosen)
            equivalent = all(all(normalize(values[chosen_pos], options) == normalize(values[database.headers.index(other)], options)
                                 for _, values in aligned.values()) for other in tied)
            if len(tied) > 1 and not equivalent and semantic not in tied:
                warnings.append(f"{file_column} is unchecked because several database fields match equally well")
                continue
            rule = f"{scored[0][2]:,} of {scored[0][3]:,} identified rows agree"
            if len(tied) > 1:
                rule += "; equivalent candidates: " + ", ".join(tied)
        else:
            rule = "Matching header or established field alias; every value is still checked"
        if comparison == "Text" and phone_column([chosen]) and phone_column([file_column]):
            comparison = "Phone"
        mappings.append(ColumnMapping(file_column, chosen, comparison))
        evidence.append({"File column": file_column, "Database column": chosen,
                         "Comparison": comparison, "Evidence": rule})
        if chosen != _semantic_target(file_column, database.headers):
            warnings.append(f"{file_column} maps to {chosen}: " + (
                "established template mapping" if established else "values agree on the same identified record"))
    return mappings, evidence, warnings
