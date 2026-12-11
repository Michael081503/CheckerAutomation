"""Run the same local checker from the command line and write an Excel report."""

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from checker import Options, Source, check_files, export_report, find_header, match_column, read_table


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--database", type=Path, nargs="+", required=True,
                        help="One or more databases; multiple databases require --auto")
    parser.add_argument("--files", type=Path, nargs="+", required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--database-sheet", default=None)
    parser.add_argument("--database-key", help="Database lookup-column header; defaults to automatic detection")
    parser.add_argument("--file-key", help="Lookup-column header to use in every file; defaults to automatic detection")
    parser.add_argument("--full-copy", action="store_true", help="Require every database row and every column")
    parser.add_argument("--auto", action="store_true",
                        help="Use the browser app's automatic worksheet, lookup and field matching")
    arguments = parser.parse_args()
    if len(arguments.database) > 1 and not arguments.auto:
        parser.error("Multiple databases require --auto.")
    if arguments.auto and (arguments.full_copy or arguments.database_sheet is not None
                           or arguments.database_key is not None or arguments.file_key is not None):
        parser.error("--auto cannot be combined with --full-copy, --database-sheet, --database-key, or --file-key.")
    if any(arguments.output.resolve() == path.resolve() for path in [*arguments.database, *arguments.files]):
        parser.error("The output must differ from every input file.")
    for name in ("database_key", "file_key"):
        value = getattr(arguments, name)
        if value is not None and not value.strip():
            parser.error(f"--{name.replace('_', '-')} must name a column header.")

    def source(path, sheet=None, key=None, database_headers=None):
        table = read_table(path, sheet, headers_only=True)
        # Preserve a missing explicit column so the checker reports an error,
        # rather than silently falling back to a different lookup key.
        column = (find_header(table.headers, key) or key.strip()) if key is not None else (match_column(table.headers, database_headers) or "CHCODE")
        return Source(path, table.sheet, column)

    if arguments.auto:
        from web_checker import Upload, prepare_uploaded_check, run_prepared_check, run_prepared_checks

        try:
            uploads = [Upload(path.name, path.read_bytes()) for path in arguments.files]
            preparations = [prepare_uploaded_check(Upload(path.name, path.read_bytes()), uploads,
                                                   retain_database=len(arguments.database) == 1)
                            for path in arguments.database]
            for path, prepared in zip(arguments.database, preparations):
                if prepared.database_error:
                    parser.error(f"Database: {path.name}: {prepared.database_error}")
            run = (run_prepared_check(preparations[0]) if len(preparations) == 1
                   else run_prepared_checks(preparations))
        except (OSError, ValueError) as error:
            parser.error(str(error))
        database, results = run.database, run.results
        arguments.output.parent.mkdir(parents=True, exist_ok=True)
        arguments.output.write_bytes(run.report)
    else:
        database = source(arguments.database[0], arguments.database_sheet, arguments.database_key)
        database_headers = read_table(database.path, database.sheet, headers_only=True).headers
        files = []
        for path in arguments.files:
            try:
                files.append(source(path, key=arguments.file_key, database_headers=database_headers))
            except Exception:
                # Let the checker report one bad file while continuing the others.
                files.append(Source(path, "", arguments.file_key.strip() if arguments.file_key is not None else "CHCODE"))
        options = Options(mapped_fields=not arguments.full_copy, require_flow_stage=True)
        results = check_files(database, files, options)
        arguments.output.parent.mkdir(parents=True, exist_ok=True)
        export_report(arguments.output, database, options, results)
    for result in results:
        print(json.dumps({"file": result.source.path.name, "identifier": result.file_identifier,
                          "database": (result.database_source or database).path.name,
                          "file_key": result.source.column, "database_key": result.database_match_column or database.column,
                          "FLOW_STAGE": result.flow_stage, "rows": len(result.records),
                          "matched": result.count("MATCHED"), "changed": result.count("DIFFERENT"),
                          "not_found": result.count("NOT FOUND"), "blank_key": result.count("BLANK KEY"),
                          "verdict": result.verdict, "checked_fields": len(result.mappings),
                          "unchecked_fields": result.ignored_columns,
                          "skipped_database_rows": len(result.skipped_database_rows), "error": result.error}))
    print(f"Report: {arguments.output.resolve()}")
    return 1 if any(result.error for result in results) else 0


if __name__ == "__main__":
    raise SystemExit(main())
