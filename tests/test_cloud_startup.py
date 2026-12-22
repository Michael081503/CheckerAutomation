"""Exercise in-process Cloud updates in an isolated Python interpreter."""

import os
import subprocess
import sys
import textwrap
import unittest
from pathlib import Path


class CloudStartupTests(unittest.TestCase):
    def test_cached_previous_release_modules_are_refreshed_before_checking(self):
        root = Path(__file__).resolve().parents[1]
        script = textwrap.dedent("""
            import io
            import sys
            from pathlib import Path
            from unittest.mock import patch

            import auto_match
            import checker
            import cms_checker
            import web_checker
            from streamlit.testing.v1 import AppTest

            sys.path.insert(0, str(Path.cwd() / "tests"))
            from test_sbf_pl_viber import BLAST_HEADERS, pl_database, pl_row
            from test_web_checker import csv_upload

            class BrowserFile(io.BytesIO):
                def __init__(self, upload):
                    super().__init__(upload.data)
                    self.name = upload.name

            database = BrowserFile(pl_database([
                ["Ana Peña", "00123", "000001", "a@example.test", "09171234567", 1001],
            ]))
            files = [BrowserFile(csv_upload("viber.csv", [BLAST_HEADERS, pl_row(name="Ana Pe\ufffda")]))]

            def uploader(label, *args, **kwargs):
                return database if kwargs.get("key", "").startswith("database_upload_") else files

            def outdated_detector(*args, **kwargs):
                raise AssertionError("The previous release's upload adapter was reused")

            # Streamlit can retain imported modules while rerunning a new entrypoint.
            if sys.argv[1] == "engine-and-adapter":
                del checker.is_datagrid_pl_viber_blast
            if sys.argv[1] == "adapter-only":
                del cms_checker.find_cms_table
            if sys.argv[1] == "previous-comparison":
                checker.COMPARISON_VERSION = 0
            if sys.argv[1] == "previous-endorsement":
                checker.COMPARISON_VERSION = 1
                del checker.is_salad_endo_pair
            if sys.argv[1] == "previous-regular":
                checker.COMPARISON_VERSION = 2
            if sys.argv[1] == "previous-hsbc-titles":
                checker.COMPARISON_VERSION = 3
            if sys.argv[1] == "previous-excel-dimensions":
                checker.COMPARISON_VERSION = 4
            if sys.argv[1] == "previous-optional-identifiers":
                checker.COMPARISON_VERSION = 5
            if sys.argv[1] == "previous-generic-matching":
                checker.COMPARISON_VERSION = 6
            if sys.argv[1] == "previous-salad-email":
                checker.COMPARISON_VERSION = 7
                del checker.is_datagrid_salad_email_blast
            if sys.argv[1] == "previous-balance-viber":
                checker.COMPARISON_VERSION = 8
                del checker.is_datagrid_balance_viber_blast
            if sys.argv[1] == "previous-discount-export":
                checker.COMPARISON_VERSION = 10
                del checker.balance_viber_database_fields
            web_checker.AUTO_DETECTION_VERSION = 7
            if sys.argv[1] == "previous-comparison":
                web_checker.AUTO_DETECTION_VERSION = 8
            if sys.argv[1] == "previous-endorsement":
                web_checker.AUTO_DETECTION_VERSION = 9
            if sys.argv[1] == "previous-regular":
                web_checker.AUTO_DETECTION_VERSION = 10
            if sys.argv[1] == "previous-hsbc-titles":
                web_checker.AUTO_DETECTION_VERSION = 11
            if sys.argv[1] == "previous-excel-dimensions":
                web_checker.AUTO_DETECTION_VERSION = 12
            if sys.argv[1] == "previous-optional-identifiers":
                web_checker.AUTO_DETECTION_VERSION = 13
            if sys.argv[1] == "previous-generic-matching":
                web_checker.AUTO_DETECTION_VERSION = 14
            if sys.argv[1] == "previous-salad-email":
                web_checker.AUTO_DETECTION_VERSION = 15
            if sys.argv[1] == "previous-balance-viber":
                web_checker.AUTO_DETECTION_VERSION = 16
            if sys.argv[1] == "previous-discount-export":
                web_checker.AUTO_DETECTION_VERSION = 18
            if sys.argv[1] == "previous-hsbc-sms-discount":
                checker.COMPARISON_VERSION = 11
                web_checker.AUTO_DETECTION_VERSION = 19
            if sys.argv[1] == "previous-blank-database-keys":
                checker.COMPARISON_VERSION = 12
                web_checker.AUTO_DETECTION_VERSION = 20
            if sys.argv[1] == "previous-cimb":
                checker.COMPARISON_VERSION = 13
                web_checker.AUTO_DETECTION_VERSION = 21
            if sys.argv[1] == "previous-cimb-email":
                checker.COMPARISON_VERSION = 14
                web_checker.AUTO_DETECTION_VERSION = 22
            if sys.argv[1] == "previous-blast-matching":
                checker.COMPARISON_VERSION = 15
                web_checker.AUTO_DETECTION_VERSION = 23
                auto_match.infer_layout = outdated_detector
            if sys.argv[1] == "previous-headerless-matching":
                checker.COMPARISON_VERSION = 16
                web_checker.AUTO_DETECTION_VERSION = 24
            if sys.argv[1] == "previous-password-support":
                web_checker.AUTO_DETECTION_VERSION = 25
            if sys.argv[1] == "previous-worksheet-selection":
                web_checker.AUTO_DETECTION_VERSION = 26
            if sys.argv[1] == "previous-cms-reference":
                checker.COMPARISON_VERSION = 17
                web_checker.AUTO_DETECTION_VERSION = 27
            if sys.argv[1] == "previous-sparse-matching":
                web_checker.AUTO_DETECTION_VERSION = 28
                auto_match.infer_layout = outdated_detector
            if sys.argv[1] == "previous-bpi-mapping":
                checker.COMPARISON_VERSION = 18
                web_checker.AUTO_DETECTION_VERSION = 29
                del checker.is_bpi_xdays_email_pair
            if sys.argv[1] == "previous-row-matching":
                checker.COMPARISON_VERSION = 19
                web_checker.AUTO_DETECTION_VERSION = 30
                del auto_match.infer_additional_fields
            if sys.argv[1] == "previous-value-matching":
                checker.COMPARISON_VERSION = 20
                web_checker.AUTO_DETECTION_VERSION = 31
                del checker.open_table_reader
            if sys.argv[1] == "previous-automatic-checker":
                checker.COMPARISON_VERSION = 22
                web_checker.AUTO_DETECTION_VERSION = 34
                del web_checker.upload_sheets
            if sys.argv[1] == "previous-manual-checker":
                checker.COMPARISON_VERSION = 23
                web_checker.AUTO_DETECTION_VERSION = 35
                del checker.preview_header
            if sys.argv[1] == "previous-manual-preview":
                checker.COMPARISON_VERSION = 24
                web_checker.AUTO_DETECTION_VERSION = 36
                del checker.suggest_manual_mappings
            if sys.argv[1] == "before-lookup-report":
                checker.COMPARISON_VERSION = 28
                web_checker.AUTO_DETECTION_VERSION = 40
            web_checker._key_column = outdated_detector

            with patch("streamlit.file_uploader", side_effect=uploader):
                app = AppTest.from_file(str(Path.cwd() / "streamlit_app.py"), default_timeout=20)
                app.run()
                assert not app.exception, [item.message for item in app.exception]
                app.button(key="run_check").click().run()
                assert not app.exception, [item.message for item in app.exception]
                run = app.session_state["check_run"]
                assert run.results[0].database_match_column == "Debtor ID"
                assert run.results[0].count("MATCHED") == 1
                assert web_checker.AUTO_DETECTION_VERSION == 41
                assert checker.COMPARISON_VERSION == 29
                assert web_checker.infer_layout is not outdated_detector
                assert callable(checker.is_salad_endo_pair)

                # Healthy modules and the completed result survive normal reruns.
                options_type = checker.Options
                detect = web_checker.prepare_uploaded_check
                app.run()
                assert not app.exception, [item.message for item in app.exception]
                assert checker.Options is options_type
                assert web_checker.prepare_uploaded_check is detect
                assert app.session_state["check_run"] is run
        """)
        earlier_releases = ("engine-and-adapter", "adapter-only", "previous-comparison", "previous-endorsement",
                            "previous-regular", "previous-hsbc-titles", "previous-excel-dimensions",
                            "previous-optional-identifiers", "previous-generic-matching", "previous-salad-email",
                            "previous-balance-viber", "previous-discount-export", "previous-hsbc-sms-discount",
                            "previous-blank-database-keys", "previous-cimb", "previous-cimb-email",
                            "previous-blast-matching", "previous-headerless-matching", "previous-password-support",
                            "previous-worksheet-selection", "previous-cms-reference", "previous-sparse-matching",
                            "previous-bpi-mapping", "previous-row-matching", "previous-value-matching",
                            "previous-automatic-checker", "previous-manual-checker", "previous-manual-preview",
                            "before-lookup-report")
        for cached in earlier_releases:
            with self.subTest(cached=cached):
                result = subprocess.run(
                    [sys.executable, "-c", script, cached], cwd=root,
                    capture_output=True, text=True, timeout=60,
                    env={**os.environ, "OPENBLAS_NUM_THREADS": "1", "OMP_NUM_THREADS": "1"},
                )
                self.assertEqual(result.returncode, 0, result.stdout + result.stderr)


if __name__ == "__main__":
    unittest.main()
