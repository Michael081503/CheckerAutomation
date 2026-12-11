"""Exercise automatic and manual worksheet selection in Streamlit."""

import io
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook
from streamlit import download_button
from streamlit.testing.v1 import AppTest

from checker import export_report
from test_auto_detection import workbook_upload
from test_password_uploads import encrypt_workbook
from test_streamlit_app import BrowserFile
from test_web_checker import csv_upload


def two_sheet_database(name):
    return workbook_upload(name, [
        ("Active Accounts", [["CHCODE", "Name"], ["00123", "Alice Smith"]]),
        ("Archive", [["CHCODE", "Name"], ["456", "Bob Jones"]]),
    ])


class DatabaseSheetSelectionTests(unittest.TestCase):
    def setUp(self):
        database = two_sheet_database("master.xlsx")
        self.databases = [BrowserFile(database)]
        self.files = [BrowserFile(csv_upload("campaign.csv", [["CHCODE", "Name"], ["00123", "Alice Smith"]]))]
        uploader_patch = patch("streamlit.file_uploader", side_effect=self.uploader)
        uploader_patch.start()
        self.addCleanup(uploader_patch.stop)
        self.app = AppTest.from_file(str(Path(__file__).resolve().parents[1] / "streamlit_app.py"), default_timeout=20)

    def uploader(self, label, *args, **kwargs):
        key = kwargs["key"]
        if not key.endswith("_0"):
            return []
        return self.databases if key.startswith("database_upload_") else self.files

    def selectbox_for(self, filename):
        return next(box for box in self.app.selectbox if box.label == f"Worksheet for {filename}")

    def select_worksheet(self, filename, sheet):
        self.selectbox_for(filename).select(sheet).run()
        self.assertFalse(self.app.exception)

    def check_files(self):
        check_button = self.app.button(key="run_check")
        self.assertFalse(check_button.disabled)
        check_button.click().run()
        self.assertFalse(self.app.exception)
        return self.app.session_state["check_run"]

    def test_selecting_a_different_database_worksheet_clears_and_changes_the_results(self):
        self.app.run()
        self.assertFalse(self.app.exception)
        self.assertEqual(self.selectbox_for("master.xlsx").options, ["Automatic", "Active Accounts", "Archive"])
        self.assertTrue(self.app.button(key="run_check").disabled)

        self.select_worksheet("master.xlsx", "Active Accounts")
        check = self.check_files()
        self.assertEqual(check.database.sheet, "Active Accounts")
        self.assertEqual(check.results[0].count("MATCHED"), 1)
        self.assertTrue(self.app.get("download_button"))

        self.select_worksheet("master.xlsx", "Archive")
        self.assertNotIn("check_run", self.app.session_state)
        self.assertFalse(self.app.get("download_button"))
        check = self.check_files()
        self.assertEqual(check.database.sheet, "Archive")
        self.assertEqual(check.results[0].count("NOT FOUND"), 1)
        report = load_workbook(io.BytesIO(check.report), read_only=True)
        try:
            self.assertEqual(report["Summary"]["B2"].value, "Archive")
        finally:
            report.close()

        self.selectbox_for("master.xlsx").select_index(0).run()
        self.assertFalse(self.app.exception)
        self.assertNotIn("check_run", self.app.session_state)
        self.assertTrue(self.app.button(key="run_check").disabled)

    def test_worksheet_selection_is_independent_for_each_uploaded_database(self):
        self.databases.append(BrowserFile(two_sheet_database("second master.xlsx")))
        self.app.run()
        self.assertFalse(self.app.exception)
        self.select_worksheet("master.xlsx", "Active Accounts")
        self.select_worksheet("second master.xlsx", "Archive")
        check = self.check_files()
        self.assertEqual([database.sheet for database in check.databases], ["Active Accounts", "Archive"])
        self.assertEqual([result.count("MATCHED") for result in check.results], [1, 0])
        self.assertEqual([result.count("NOT FOUND") for result in check.results], [0, 1])

    def test_automatic_can_check_a_selected_campaign_worksheet(self):
        self.databases = [BrowserFile(csv_upload("master.csv", [["CHCODE", "Name"], ["00123", "Alice Smith"]]))]
        self.files = [BrowserFile(workbook_upload("campaign.xlsx", [
            ("Current", [["Notes"], ["CHCODE", "Name"], ["00123", "Alice Smith"]]),
            ("Archive", [["CHCODE", "Name"], ["999", "Other Name"]]),
        ]))]
        self.app.run()
        self.assertFalse(self.app.exception)
        self.assertEqual(self.selectbox_for("campaign.xlsx").options, ["Automatic", "Current", "Archive"])
        item = self.app.session_state["preparation"][0].files[0]
        self.assertIn("Select a worksheet", item.error)

        self.select_worksheet("campaign.xlsx", "Current")
        item = self.app.session_state["preparation"][0].files[0]
        self.assertEqual((item.inspection.header_row, item.source.column), (2, "CHCODE"))
        result = self.check_files().results[0]
        self.assertEqual(result.source.sheet, "Current")
        self.assertEqual(result.count("MATCHED"), 1)

        self.select_worksheet("campaign.xlsx", "Archive")
        self.assertNotIn("check_run", self.app.session_state)
        self.assertEqual(self.check_files().results[0].count("NOT FOUND"), 1)

    def test_an_encrypted_database_offers_worksheets_after_unlock(self):
        password = "encrypted sheet test password"
        encrypted = encrypt_workbook(two_sheet_database("secure.xlsx"), password)
        self.databases = [BrowserFile(encrypted)]
        self.app.run()
        self.assertFalse(self.app.exception)
        self.assertFalse(self.app.selectbox)

        fingerprint = encrypted.fingerprint
        self.app.text_input(key=f"workbook_password_{fingerprint}").set_value(password)
        self.app.button(key=f"FormSubmitter:unlock_form_{fingerprint}-Unlock file").click().run()
        self.assertFalse(self.app.exception)
        self.assertEqual(self.selectbox_for("secure.xlsx").options, ["Automatic", "Active Accounts", "Archive"])
        self.select_worksheet("secure.xlsx", "Active Accounts")
        self.assertEqual(self.check_files().results[0].count("MATCHED"), 1)

    def choose_header(self, label, header):
        box = next(box for box in self.app.selectbox if box.label == label)
        self.assertIn(header, box.options)
        box.select(header).run()
        self.assertFalse(self.app.exception)

    def test_manual_selects_both_sheets_and_allows_unfamiliar_headers(self):
        self.databases = [BrowserFile(workbook_upload("master.xlsx", [
            ("Index", [["Ignore this sheet"]]),
            ("Accounts", [["Master export"], ["Reference", "Customer", None, "Customer"],
                          ["001", "A", None, "North"], ["001", "B", None, "South"]]),
        ]))]
        self.files = [BrowserFile(workbook_upload("campaign.xlsx", [
            ("East", [["Ticket", "Region", "FLOW_STAGE"], ["001", "South", "ONE"],
                      ["001", "West", "TWO"], ["1", "North", "ONE"], ["", "North", "ONE"]]),
            ("West", [["Other ID", "Mobile"], ["001", "09171234567"]]),
        ]))]
        self.app.run().radio(key="check_mode").set_value("Manual").run()
        self.assertTrue(self.app.button(key="run_check").disabled)
        self.assertEqual(self.selectbox_for("campaign.xlsx").options, ["East", "West"])
        self.select_worksheet("master.xlsx", "Accounts")
        next(field for field in self.app.number_input if field.label == "Header row for master.xlsx").set_value(2).run()
        self.choose_header("Database lookup column for master.xlsx", "Reference")
        self.select_worksheet("campaign.xlsx", "East")
        self.choose_header("File lookup column for campaign.xlsx", "Ticket")
        next(box for box in self.app.checkbox if box.label == "Choose comparison fields manually").check().run()
        self.app.multiselect[0].set_value(["Region"]).run()
        self.assertTrue(self.app.button(key="run_check").disabled)
        self.choose_header("Database column for Region", "Customer [2]")

        check = self.check_files()
        result = check.results[0]
        self.assertEqual((result.source.sheet, result.database_source.sheet), ("East", "Accounts"))
        self.assertEqual([row[:3] for row in result.records], [
            (2, "MATCHED", "4"), (3, "DIFFERENT", "3"), (4, "NOT FOUND", ""), (5, "BLANK KEY", "")])
        self.assertEqual(result.ignored_columns, ["FLOW_STAGE"])
        with io.BytesIO(check.report) as report_data:
            report = load_workbook(report_data, read_only=True)
            try:
                self.assertEqual(report["Summary"]["C9"].value, "East")
                self.assertEqual(report["Mappings 001"]["B3"].value, "Customer [2]")
            finally:
                report.close()

        self.select_worksheet("campaign.xlsx", "West")
        self.assertNotIn("check_run", self.app.session_state)
        self.assertTrue(self.app.button(key="run_check").disabled)
        self.choose_header("File lookup column for campaign.xlsx", "Other ID")
        self.assertEqual(self.check_files().results[0].count("MATCHED"), 1)

    def test_manual_lookup_automatically_checks_maya_name_and_email_from_that_record(self):
        self.databases = [BrowserFile(workbook_upload("endorsement.xlsx", [
            ("ACTIVE", [["PLACEMENT", "ACCOUNT NUMBER", "ENDO STAT", "NAME", "LAST_NAME", "EMAIL_ADDRESS",
                         "OUTSOURCED_CASE_ID", "ACCOUNT_NUMBER", "PRODUCT_NAME"],
                        ["Export", 111, "Active", "Example Middle De One", "De One", "one@example.test",
                         "case1", "external1", "Loan"],
                        ["Export", 222, "Active", "Example Two", "Two", "two@example.test",
                         "case2", "external2", "Loan"]]),
        ]))]
        self.files = [BrowserFile(csv_upload("maya.csv", [
            ["email", "cc", "name", "primary_key", "indexone_uid"],
            ["one@example.test", "", "E De One", "external1", ""],
            ["two@example.test", "", "E Two", "external1", ""],
            ["two@example.test", "", "E Two", "222", ""],
        ]))]
        self.app.run().radio(key="check_mode").set_value("Manual").run()
        self.choose_header("Database lookup column for endorsement.xlsx", "ACCOUNT_NUMBER")
        self.choose_header("File lookup column for maya.csv", "primary_key")
        self.assertFalse(self.app.multiselect)
        self.assertIn("email → EMAIL_ADDRESS\nname → NAME", [item.value for item in self.app.text])

        with (patch("web_checker.export_report", wraps=export_report) as export,
              patch("streamlit.download_button", wraps=download_button) as download):
            check = self.check_files()
            export.assert_not_called()
            get_report = download.call_args.kwargs["data"]
            report_data = get_report()
            self.assertIs(get_report(), report_data)
            export.assert_called_once()
        result = check.results[0]
        self.assertEqual(result.database_match_column, "ACCOUNT_NUMBER")
        self.assertEqual([row[1] for row in result.records], ["MATCHED", "DIFFERENT", "NOT FOUND"])
        self.assertEqual(result.ignored_columns, ["cc", "indexone_uid"])
        self.assertEqual([(issue[2], issue[4]) for issue in result.differences], [
            ("email → EMAIL_ADDRESS", "one@example.test"), ("name → NAME", "E De One"),
        ])
        report = load_workbook(io.BytesIO(report_data), read_only=True)
        try:
            self.assertIn("full LAST_NAME", report["Mappings 001"]["E4"].value)
        finally:
            report.close()

        self.choose_header("Database lookup column for endorsement.xlsx", "ACCOUNT NUMBER")
        self.assertNotIn("check_run", self.app.session_state)
        self.assertEqual([row[1] for row in self.check_files().results[0].records], ["NOT FOUND", "NOT FOUND", "MATCHED"])

    def test_manual_csv_uses_the_selected_header_row_and_lookup(self):
        self.databases = [BrowserFile(csv_upload("master.csv", [["Reference", "Alt"], ["001", "XYZ"]]))]
        self.files = [BrowserFile(csv_upload("campaign.csv", [["Report export"], ["Ref", "ID"], ["001", "unknown"]]))]
        self.app.run().radio(key="check_mode").set_value("Manual").run()
        next(field for field in self.app.number_input if field.label == "Header row for campaign.csv").set_value(2).run()
        self.choose_header("Database lookup column for master.csv", "Reference")
        self.choose_header("File lookup column for campaign.csv", "Ref")
        self.assertEqual(self.check_files().results[0].records[0][:2], (3, "MATCHED"))

        self.choose_header("File lookup column for campaign.csv", "ID")
        self.assertNotIn("check_run", self.app.session_state)
        self.assertEqual(self.check_files().results[0].records[0][:2], (3, "NOT FOUND"))

    def test_manual_reuses_previews_when_adding_a_file(self):
        from web_checker import inspect_upload

        self.databases = [BrowserFile(csv_upload("master.csv", [["Reference"], ["001"]]))]
        with patch("web_checker.inspect_upload", wraps=inspect_upload) as preview:
            self.app.run().radio(key="check_mode").set_value("Manual").run()
            self.assertFalse(self.app.exception)
            self.assertEqual(preview.call_count, 2)

            self.files.append(BrowserFile(csv_upload("second.csv", [["Reference"], ["001"]])))
            preview.reset_mock()
            self.app.run()
            self.assertFalse(self.app.exception)
            self.assertEqual([call.args[0].name for call in preview.call_args_list], ["second.csv"])

    def test_switching_modes_reuses_detection_and_keeps_each_modes_choices(self):
        from web_checker import prepare_uploaded_check

        with patch("web_checker.prepare_uploaded_check", wraps=prepare_uploaded_check) as detect:
            self.app.run()
            self.select_worksheet("master.xlsx", "Archive")
            self.assertEqual(self.check_files().results[0].count("NOT FOUND"), 1)
            prepared = self.app.session_state["preparation"]
            detect.reset_mock()

            self.app.radio(key="check_mode").set_value("Manual").run()
            self.select_worksheet("master.xlsx", "Active Accounts")
            self.choose_header("Database lookup column for master.xlsx", "CHCODE")
            self.choose_header("File lookup column for campaign.csv", "CHCODE")
            self.assertEqual(self.check_files().results[0].count("MATCHED"), 1)

            self.app.radio(key="check_mode").set_value("Automatic").run()
            self.assertEqual(self.selectbox_for("master.xlsx").value, "Archive")
            self.assertTrue(self.selectbox_for("master.xlsx").proto.set_value)
            self.assertIs(self.app.session_state["preparation"], prepared)
            self.app.radio(key="check_mode").set_value("Manual").run()
            self.assertEqual(self.selectbox_for("master.xlsx").value, "Active Accounts")
            self.assertTrue(self.selectbox_for("master.xlsx").proto.set_value)
            self.assertEqual(self.check_files().results[0].count("MATCHED"), 1)
            detect.assert_not_called()

    def test_switching_from_manual_waits_for_check_before_scanning(self):
        from web_checker import prepare_cms_files, prepare_uploaded_check

        databases, self.databases = self.databases, []
        files, self.files = self.files, []
        self.app.run().radio(key="check_mode").set_value("Manual").run()
        self.databases, self.files = databases, files
        self.app.run()
        with (patch("web_checker.prepare_uploaded_check", wraps=prepare_uploaded_check) as detect,
              patch("web_checker.prepare_cms_files", wraps=prepare_cms_files) as cms):
            self.app.radio(key="check_mode").set_value("Automatic").run()
            self.select_worksheet("master.xlsx", "Active Accounts")
            detect.assert_not_called()
            cms.assert_not_called()
            self.assertFalse(self.app.button(key="preview_detection").disabled)
            self.assertEqual(self.check_files().results[0].count("MATCHED"), 1)
            self.assertEqual(detect.call_count, 1)
            self.assertEqual(cms.call_count, 1)

    def test_apply_lookup_only_fills_files_with_matching_headers(self):
        self.files.extend([
            BrowserFile(csv_upload("matching.csv", [["CHCODE", "Name"], ["00123", "Alice Smith"]])),
            BrowserFile(csv_upload("different.csv", [["Other ID", "Name"], ["00123", "Alice Smith"]])),
        ])
        self.app.run().radio(key="check_mode").set_value("Manual").run()
        self.select_worksheet("master.xlsx", "Active Accounts")
        self.choose_header("Database lookup column for master.xlsx", "CHCODE")
        self.choose_header("File lookup column for campaign.csv", "CHCODE")
        button = next(button for button in self.app.button if "matching headers" in button.label)
        button.click().run()
        dropdowns = {box.label: box.value for box in self.app.selectbox}
        self.assertEqual(dropdowns["File lookup column for matching.csv"], "CHCODE")
        self.assertIsNone(dropdowns["File lookup column for different.csv"])
        self.choose_header("File lookup column for different.csv", "Other ID")
        self.assertEqual([result.count("MATCHED") for result in self.check_files().results], [1, 1, 1])


if __name__ == "__main__":
    unittest.main()
