"""Exercise workbook password prompts through the browser workflow."""

import io
import unittest
from pathlib import Path
from unittest.mock import patch

from msoffcrypto.format.ooxml import OOXMLFile
from openpyxl import load_workbook
from streamlit.proto.TextInput_pb2 import TextInput
from streamlit.testing.v1 import AppTest

from test_streamlit_app import BrowserFile
from test_web_checker import database_upload, xlsx_upload
from web_checker import Upload


def encrypt_workbook(upload, password):
    output = io.BytesIO()
    OOXMLFile(io.BytesIO(upload.data)).encrypt(password, output)
    return Upload(upload.name, output.getvalue())


class PasswordUploadTests(unittest.TestCase):
    def setUp(self):
        self.database = BrowserFile(database_upload())
        self.blast = xlsx_upload("campaign.xlsx", [["CHCODE", "Name"], ["00123", "Alice Smith"]])
        self.files = [BrowserFile(self.blast)]
        uploader_patch = patch("streamlit.file_uploader", side_effect=self.uploader)
        uploader_patch.start()
        self.addCleanup(uploader_patch.stop)
        self.app = AppTest.from_file(str(Path(__file__).resolve().parents[1] / "streamlit_app.py"), default_timeout=20)

    def uploader(self, label, *args, **kwargs):
        key = kwargs["key"]
        if key.startswith("database_upload_"):
            return self.database if key.endswith("_0") else None
        return self.files if key.endswith("_0") else []

    def submit_password(self, upload, password):
        fingerprint = upload.fingerprint
        field = self.app.text_input(key=f"workbook_password_{fingerprint}")
        field.set_value(password)
        self.app.button(key=f"FormSubmitter:unlock_form_{fingerprint}-Unlock file").click().run()
        self.assertFalse(self.app.exception)

    def check_files(self):
        self.assertFalse(self.app.button(key="run_check").disabled)
        self.app.button(key="run_check").click().run()
        self.assertFalse(self.app.exception)
        return self.app.session_state["check_run"].results

    def test_encrypted_database_prompts_and_accepts_a_retry(self):
        password = " database password 123 "
        encrypted = encrypt_workbook(database_upload(), password)
        self.database = BrowserFile(encrypted)
        self.app.run()
        self.assertFalse(self.app.exception)
        password_key = f"workbook_password_{encrypted.fingerprint}"
        self.assertTrue(self.app.button(key="run_check").disabled)
        self.assertEqual(self.app.text_input(key=password_key).proto.type, TextInput.PASSWORD)

        self.submit_password(encrypted, "incorrect")
        self.assertTrue(self.app.button(key="run_check").disabled)
        self.assertEqual(self.app.text_input(key=password_key).value, "")
        self.assertIn("Incorrect password. Try again.", [error.value for error in self.app.error])

        self.submit_password(encrypted, password)
        self.assertFalse(self.app.text_input)
        self.assertNotIn(password_key, self.app.session_state)
        self.assertEqual(self.check_files()[0].count("MATCHED"), 1)

    def test_encrypted_blast_can_be_unlocked_after_other_files_are_checked(self):
        password = "blast password 456"
        locked_blast = xlsx_upload("locked campaign.xlsx", [["CHCODE", "Name"], ["456", "Bob Jones"]])
        encrypted = encrypt_workbook(locked_blast, password)
        self.files.append(BrowserFile(encrypted))
        self.app.run()
        self.assertFalse(self.app.exception)
        self.assertEqual(len(self.app.text_input), 1)

        checked, locked = self.check_files()
        self.assertEqual(checked.count("MATCHED"), 1)
        self.assertEqual(locked.verdict, "ERROR")
        self.assertIn("password", locked.error.lower())

        self.submit_password(encrypted, password)
        self.assertNotIn("check_run", self.app.session_state)
        self.assertFalse(self.app.text_input)
        checked, unlocked = self.check_files()
        self.assertEqual(checked.count("MATCHED"), 1)
        self.assertEqual(unlocked.count("MATCHED"), 1)
        self.assertEqual(unlocked.source.path.name, locked_blast.name)

    def test_sheet_editing_protection_does_not_prompt_for_an_open_password(self):
        workbook = load_workbook(io.BytesIO(self.blast.data))
        output = io.BytesIO()
        try:
            workbook.active.protection.set_password("worksheet editing password")
            workbook.save(output)
        finally:
            workbook.close()
        self.files = [BrowserFile(Upload(self.blast.name, output.getvalue()))]
        self.app.run()
        self.assertFalse(self.app.exception)
        self.assertFalse(self.app.text_input)
        self.assertEqual(self.check_files()[0].count("MATCHED"), 1)


if __name__ == "__main__":
    unittest.main()
