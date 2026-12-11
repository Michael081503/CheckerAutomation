"""Exercise worksheet selection for uploaded databases in Streamlit."""

import io
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest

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


if __name__ == "__main__":
    unittest.main()
