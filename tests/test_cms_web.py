"""Exercise CMS roster checks through the browser workflow."""

import io
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook
from streamlit.proto.TextInput_pb2 import TextInput
from streamlit.testing.v1 import AppTest

from test_auto_detection import workbook_upload
from test_password_uploads import encrypt_workbook
from test_streamlit_app import BrowserFile
from test_web_checker import csv_upload, database_upload, xlsx_upload


class CmsWebTests(unittest.TestCase):
    def setUp(self):
        self.database = None
        self.files = []
        self.password = "synthetic CMS password"
        self.reference = encrypt_workbook(xlsx_upload("CMS agent reference.xlsx", [
            ["Agent full name", "CMS tag"], ["Lee, Joseph", "ORBIT"],
        ]), self.password)
        uploader = patch("streamlit.file_uploader", side_effect=self.uploader)
        uploader.start()
        self.addCleanup(uploader.stop)
        reference_loader = patch("web_checker.saved_cms_reference", return_value=self.reference)
        self.load_reference = reference_loader.start()
        self.addCleanup(reference_loader.stop)
        self.app = AppTest.from_file(str(Path(__file__).resolve().parents[1] / "streamlit_app.py"), default_timeout=20)

    def uploader(self, label, *args, **kwargs):
        key = kwargs["key"]
        if key.startswith("database_upload_"):
            return self.database if key.endswith("_0") else None
        return self.files if key.endswith("_0") else []

    def unlock_reference(self):
        fingerprint = self.reference.fingerprint
        password = self.app.text_input(key=f"workbook_password_{fingerprint}")
        self.assertEqual(password.proto.type, TextInput.PASSWORD)
        password.set_value(self.password)
        self.app.button(key=f"FormSubmitter:unlock_form_{fingerprint}-Unlock file").click().run()
        self.assertFalse(self.app.exception)
        self.assertFalse(self.app.text_input)

    def check(self):
        button = self.app.button(key="run_check")
        self.assertFalse(button.disabled)
        button.click().run()
        self.assertFalse(self.app.exception)
        return self.app.session_state["check_run"]

    def test_upload_without_cms_never_requests_roster_password(self):
        self.database = BrowserFile(database_upload())
        self.files = [BrowserFile(csv_upload("accounts.csv", [
            ["CHCODE", "Name", "Notes"], ["00123", "Alice Smith", "CMS"],
        ]))]
        self.app.run()
        self.assertFalse(self.app.exception)
        self.assertFalse(self.app.text_input)
        run = self.check()
        self.assertEqual(run.results[0].count("MATCHED"), 1)
        self.assertFalse(run.cms_results)
        self.load_reference.assert_not_called()

    def test_cms_only_file_works_after_unlocking_and_preserves_all_rows(self):
        self.files = [BrowserFile(csv_upload("tags.csv", [
            ["cMs", "Notes"], ["UNKNOWN", "review"], [" orbit ", "match"], ["", "blank field"],
        ]))]
        self.app.run()
        self.assertFalse(self.app.exception)
        self.assertTrue(self.app.button(key="run_check").disabled)
        self.unlock_reference()
        run = self.check()
        self.assertEqual(len(run.all_results), 1)
        result = run.all_results[0]
        self.assertEqual(result.database_source.path.name, "CMS agent reference.xlsx")
        self.assertEqual([row[:2] for row in result.records], [
            (2, "NOT FOUND"), (3, "MATCHED"), (4, "BLANK KEY"),
        ])
        self.assertEqual(result.records[1][3], (" orbit ", "match"))
        self.assertEqual(result.cms_agent_names, {3: "Lee, Joseph"})
        book = load_workbook(io.BytesIO(run.report), read_only=True, data_only=True)
        try:
            detail = list(book["File 001"].values)
            self.assertEqual(detail[0][-1], "Matched CMS agent full name")
            self.assertEqual(detail[2][-1], "Lee, Joseph")
        finally:
            book.close()

    def test_cms_and_account_results_appear_together_in_the_report(self):
        self.database = BrowserFile(database_upload())
        self.files = [BrowserFile(csv_upload("accounts_and_tags.csv", [
            ["CHCODE", "Name", "CMS"],
            ["00123", "Alice Smith", "UNKNOWN"], ["456", "Bob Jones", "Joseph Lee"],
        ]))]
        self.app.run()
        self.assertFalse(self.app.exception)
        self.unlock_reference()
        run = self.check()
        account, cms = run.all_results
        self.assertEqual(account.count("MATCHED"), 2)
        self.assertIsNone(account.cms_agent_names)
        self.assertEqual([row[1] for row in cms.records], ["NOT FOUND", "MATCHED"])
        self.assertEqual(cms.cms_agent_names, {3: "Lee, Joseph"})
        self.assertEqual(run.matched_in_all, 2)
        book = load_workbook(io.BytesIO(run.report), read_only=True, data_only=True)
        try:
            self.assertEqual(next(book["File 001"].values)[-1], "CMS")
            self.assertEqual(next(book["File 002"].values)[-1], "Matched CMS agent full name")
        finally:
            book.close()

    def test_automatic_cms_check_uses_the_selected_worksheet(self):
        self.files = [BrowserFile(workbook_upload("tags.xlsx", [
            ("Archive", [["CMS"], ["UNKNOWN"]]),
            ("Current", [["CMS"], ["ORBIT"]]),
        ]))]
        self.app.run()
        self.assertFalse(self.app.exception)
        self.app.selectbox[0].select("Current").run()
        self.unlock_reference()
        result = self.check().results[0]
        self.assertEqual(result.source.sheet, "Current")
        self.assertEqual(result.count("MATCHED"), 1)

    def test_switching_to_automatic_discovers_cms_on_request_and_keeps_the_unlock(self):
        self.app.run().radio(key="check_mode").set_value("Manual").run()
        self.files = [BrowserFile(csv_upload("tags.csv", [["CMS"], ["ORBIT"]]))]
        self.app.radio(key="check_mode").set_value("Automatic").run()
        self.assertFalse(self.app.text_input)
        self.app.button(key="preview_detection").click().run()
        self.unlock_reference()
        self.assertEqual(self.check().results[0].count("MATCHED"), 1)
        self.app.radio(key="check_mode").set_value("Manual").run()
        self.app.radio(key="check_mode").set_value("Automatic").run()
        self.assertFalse(self.app.text_input)
        self.assertEqual(self.check().results[0].count("MATCHED"), 1)


if __name__ == "__main__":
    unittest.main()
