import io
import unittest

from openpyxl import load_workbook

from test_auto_detection import workbook_upload
from test_web_checker import csv_upload
from web_checker import prepare_uploaded_check, run_prepared_check


MASTER = ["ACC NUM", "OB", "MAX DISCOUNT", "PLACEMENT", "EMAILS"]
CAMPAIGN = ["MAX_DISC", "email", "indexone_uid", "OB", "primary_key", "name"]


class MbtcWriteOffTests(unittest.TestCase):
    def test_selects_worksheet_by_account_and_requires_all_fields_on_one_row(self):
        database = workbook_upload("reference.xlsx", [
            ("Other", [MASTER, ["002", 12, 3, "Prior", "two@example.test"]]),
            ("Without email", [MASTER[:-1], ["001", 1000, 68.545, "AP"]]),
            ("Current", [
                ["Write-off export"],
                MASTER,
                ["001", 1000.004, 68.545, "Current", "one@example.test"],
                ["002", 12, 3, "Current", "two@example.test"],
                ["003", 12, 3, "Current", "first@example.test"],
                ["003", 24, 6, "Current", "second@example.test"],
            ]),
        ])
        blast = csv_upload("campaign.csv", [
            CAMPAIGN,
            ["68.55", " ONE@example.test ", "002", "1,000.00", "001", "Unchecked One"],
            ["3.00", "one@example.test", "001", "12.00", "002", "Unchecked Two"],
            ["68.54", "one@example.test", "002", "1,000.00", "001", "Unchecked One"],
            ["68.55", "one@example.test", "002", "1,000.00", "1", "Unchecked One"],
            ["68.55", "one@example.test", "002", "1,000.00", "", "Unchecked One"],
            ["3.00", "second@example.test", "001", "12.00", "003", "Unchecked Three"],
        ])

        prepared = prepare_uploaded_check(database, [blast], retain_database=True)
        self.assertEqual(prepared.database_error, "")
        self.assertEqual((prepared.database.sheet, prepared.database.column), ("Current", "ACC NUM"))
        self.assertEqual(prepared.database_info.header_row, 2)
        self.assertEqual(prepared.files[0].source.column, "primary_key")

        run = run_prepared_check(prepared)
        result, = run.results
        self.assertFalse(result.match_any_field)
        self.assertEqual([row[:3] for row in result.records], [
            (2, "MATCHED", "3"), (3, "DIFFERENT", "4"), (4, "DIFFERENT", "3"),
            (5, "NOT FOUND", ""), (6, "BLANK KEY", ""), (7, "DIFFERENT", "5"),
        ])
        self.assertEqual([(item.file_column, item.database_column, item.comparison) for item in result.mappings], [
            ("primary_key", "ACC NUM", "Text"),
            ("MAX_DISC", "MAX DISCOUNT", "Currency"),
            ("email", "EMAILS", "Text"),
            ("OB", "OB", "Currency"),
        ])
        self.assertEqual(result.ignored_columns, ["indexone_uid", "name"])
        self.assertEqual({issue[2] for issue in result.differences},
                         {"email → EMAILS", "MAX_DISC → MAX DISCOUNT"})
        report = load_workbook(io.BytesIO(run.report), read_only=True)
        try:
            self.assertEqual(report["Summary"]["B2"].value, "Current")
            self.assertIn("Differences 001", report.sheetnames)
            self.assertTrue(any("Rounded half-up to two decimal places; commas ignored" in row
                                for row in report["Mappings 001"].values))
            self.assertEqual(list(report["Lookup matches"].values)[1:], [
                ("001", "001", "MATCHED", "campaign.csv", "CSV", 2, "primary_key", "reference.xlsx", "Current", 3, "ACC NUM"),
                ("002", "002", "DIFFERENT", "campaign.csv", "CSV", 3, "primary_key", "reference.xlsx", "Current", 4, "ACC NUM"),
                ("001", "001", "DIFFERENT", "campaign.csv", "CSV", 4, "primary_key", "reference.xlsx", "Current", 3, "ACC NUM"),
                ("003", "003", "DIFFERENT", "campaign.csv", "CSV", 7, "primary_key", "reference.xlsx", "Current", 5, "ACC NUM"),
            ])
        finally:
            report.close()

    def test_ambiguous_accounts_require_worksheet_selection(self):
        database = workbook_upload("reference.xlsx", [
            ("East", [MASTER, ["001", 12, 3, "Current", "one@example.test"],
                      ["003", 12, 3, "Current", "three@example.test"]]),
            ("West", [MASTER, ["002", 12, 3, "Current", "two@example.test"],
                      ["003", 12, 3, "Current", "three@example.test"]]),
        ])
        for keys in [("001", "002"), ("003",), ("999",)]:
            with self.subTest(keys=keys):
                blast = csv_upload("campaign.csv", [
                    CAMPAIGN, *[["3", "one@example.test", "", "12", key, ""] for key in keys],
                ])
                prepared = prepare_uploaded_check(database, [blast])
                self.assertIn("Select a worksheet", prepared.database_error)

        selected = prepare_uploaded_check(database, [blast], database_sheet="East")
        self.assertEqual(selected.database_error, "")
        self.assertEqual(run_prepared_check(selected).results[0].count("NOT FOUND"), 1)

    def test_missing_campaign_field_is_reported(self):
        database = csv_upload("reference.csv", [MASTER, ["001", 12, 3, "Current", "one@example.test"]])
        blast = csv_upload("campaign.csv", [
            ["primary_key", "email", "OB"], ["001", "one@example.test", 12],
        ])
        prepared = prepare_uploaded_check(database, [blast])
        self.assertIn("require primary_key, email, OB, and MAX_DISC", prepared.files[0].error)
