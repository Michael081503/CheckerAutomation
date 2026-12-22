"""Synthetic coverage for CMS tags and roster names."""

import tempfile
import unittest
from pathlib import Path

from cms_checker import CMS_LOOKUP, CmsWorksheetError, check_cms_table, find_cms_table, read_cms_roster
from test_auto_detection import workbook_upload
from test_web_checker import csv_upload, xlsx_upload


class CmsCheckerTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.folder = Path(directory.name)

    def save(self, upload):
        path = self.folder / upload.name
        path.write_bytes(upload.data)
        return path

    def roster(self, rows):
        return read_cms_roster(self.save(xlsx_upload("agent cms.xlsx", [
            ["Agent full name", "CMS tag"], *rows,
        ])))

    def test_tags_and_full_names_match_without_changing_blast_values(self):
        roster = self.roster([["De la Cruz, Ana M.", "AXIS"], ["Lee, Joseph", "ORBIT"]])
        target = find_cms_table(self.save(csv_upload("blast.csv", [
            ["CHCODE", "  cMs ", "Remark"],
            ["001", " axis ", "Original"],
            ["002", "Ana M De la Cruz", ""],
            ["003", "DE LA CRUZ, ANA M.", ""],
            ["004", "Joe Lee", ""],
            ["005", "  ", ""],
            ["006", "ÓRBIT", ""],
            ["007", "ORBIT", ""],
        ])))
        result = check_cms_table(roster, target)
        self.assertEqual(result.source.column, "cMs")
        self.assertEqual(result.database_match_column, CMS_LOOKUP)
        self.assertEqual(result.database_source.sheet, "Sheet")
        self.assertEqual([row[:3] for row in result.records], [
            (2, "MATCHED", "2"), (3, "MATCHED", "2"), (4, "MATCHED", "2"),
            (5, "NOT FOUND", ""), (6, "BLANK KEY", ""), (7, "NOT FOUND", ""), (8, "MATCHED", "3"),
        ])
        self.assertEqual(result.records[0][3], ("001", " axis ", "Original"))
        self.assertEqual(result.cms_agent_names, {
            2: "De la Cruz, Ana M.", 3: "De la Cruz, Ana M.",
            4: "De la Cruz, Ana M.", 8: "Lee, Joseph",
        })
        self.assertEqual(result.ignored_columns, ["CHCODE", "Remark"])
        self.assertEqual([(item.blast_value, item.database_value, item.database_column)
                          for item in result.lookup_matches], [
            (" axis ", "AXIS", "CMS tag"),
            ("Ana M De la Cruz", "De la Cruz, Ana M.", "Agent full name"),
            ("DE LA CRUZ, ANA M.", "De la Cruz, Ana M.", "Agent full name"),
            ("ORBIT", "ORBIT", "CMS tag"),
        ])

    def test_standalone_cms_header_is_kept_when_a_tag_looks_like_a_header(self):
        roster = self.roster([["Morris, Taylor", "CHCODE"]])
        target = find_cms_table(self.save(xlsx_upload("blast.xlsx", [["CMS"], ["CHCODE"]])))
        result = check_cms_table(roster, target)
        self.assertEqual(result.records, [(2, "MATCHED", "2", ("CHCODE",))])

    def test_non_cms_file_is_ignored_and_multiple_cms_worksheets_are_reported(self):
        plain = self.save(csv_upload("plain.csv", [["CHCODE", "Notes"], ["001", "CMS"]]))
        self.assertIsNone(find_cms_table(plain))
        ambiguous = self.save(workbook_upload("multiple.xlsx", [
            ("First", [["CMS"], ["AXIS"]]),
            ("Second", [["CMS"], ["ORBIT"]]),
        ]))
        with self.assertRaisesRegex(CmsWorksheetError, "More than one worksheet"):
            find_cms_table(ambiguous)

    def test_equivalent_duplicate_names_are_safe_but_conflicting_tags_do_not_pass(self):
        roster = self.roster([["Lee, Joseph", "AXIS"], ["Joseph Lee", "ORBIT"], ["Brown, Helen", "ORBIT"]])
        target = find_cms_table(self.save(csv_upload("names.csv", [["CMS"], ["Joseph Lee"]])))
        result = check_cms_table(roster, target)
        self.assertEqual(result.records, [(2, "MATCHED", "2, 3", ("Joseph Lee",))])
        ambiguous = find_cms_table(self.save(csv_upload("conflict.csv", [["CMS"], ["ORBIT"]])))
        with self.assertRaisesRegex(ValueError, "source row 2 matches multiple agent names"):
            check_cms_table(roster, ambiguous)


if __name__ == "__main__":
    unittest.main()
