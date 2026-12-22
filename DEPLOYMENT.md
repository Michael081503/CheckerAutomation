# Deploy the CHCODE checker to Streamlit Community Cloud

The Cloud entrypoint is **`streamlit_app.py`**. The app uses the existing CHCODE comparison engine and works with browser uploads; it does not depend on Windows paths or Tkinter.

## Files to put in GitHub

Keep this layout at the root of the repository:

```text
streamlit_app.py
streamlit_ui.css
assets/
    doom-fortress.webp
    new-year-2027-fireworks.webp
    thor-odinforce.webp
web_checker.py
checker.py
auto_match.py
cms_checker.py
requirements.txt
.gitignore
README.md
DEPLOYMENT.md
.streamlit/
    config.toml
```

Include the stylesheet and banner artwork at the paths shown above. Every deployment bundle, including `artifacts/streamlit-cloud-ready.zip` if provided, must contain `auto_match.py` and `cms_checker.py` alongside the other Python files above. `web_checker.py` imports them at startup. Extract a ZIP before adding its files to GitHub; Streamlit deploys from the repository, not directly from the ZIP. Local desktop files and tests are optional for deployment.

| File | Purpose |
| --- | --- |
| `streamlit_app.py` | Browser upload workflow, detected field evidence, results, and report download |
| `web_checker.py` | Session upload adapter and automatic worksheet/layout preparation |
| `checker.py` | Excel/CSV reading, same-record comparison, and Excel report generation |
| `auto_match.py` | PARKED/LEGACY assignment mappings and conservative inference for unfamiliar exports |
| `cms_checker.py` | CMS tag and full-name matching for blasts with a `CMS` header |
| `requirements.txt` | Pinned Streamlit, openpyxl, and Excel password support dependencies |
| `.streamlit/config.toml` | Theme and per-file upload limit |

Upload actual database and campaign files through the app. They are not required in GitHub. The `.gitignore` excludes Excel and CSV data, generated reports, temporary upload folders, and `.streamlit/secrets.toml`.

To enable CMS checks, provision `cms_agent_reference.enc` alongside the app files in an environment approved to store the encrypted agent roster. Keep the reference password in private storage. The app prompts for it when an uploaded blast has a `CMS` header and keeps the unlocked reference in the current session.

## PARKED, LEGACY, and new layouts

Upload `PARKED.xlsx` as the database with `PARKED TEMPLATE.csv` as the file to check. After downloading that result, use **Clear files** under the upload panels and upload `LEGACY.xlsx` with `LEGACY TEMPLATE.csv`. Local sample inspection counted 2,324 PARKED template rows and 1,470 LEGACY template rows, excluding headers.

These templates check four fields on one debtor record. PARKED's unnamed column K is displayed as `Unnamed column K`; LEGACY's named `Debtor` column serves the same purpose:

| Template column | Database column |
| --- | --- |
| `Unnamed column K` (PARKED) or `Debtor` (LEGACY) | `Debtor ID` lookup |
| `FullName` | `Name` |
| `LastName` | `Account No.` |
| `Phone` | `Email`, compared as a phone number |

The database's `Email` field contains phone numbers in these supplied layouts, and the template's `LastName` contains account numbers. Keep these established mappings even when all uploaded values differ; the checker reports those differences on the debtor's own record. `FirstName`, `CHCode`, `OB`, `Monthly`, `Terms`, `Promo`, and `Level` remain **NOT CHECKED**, including staff assignments and blank campaign fields. Original values and column positions are preserved, and missing `FLOW_STAGE` uses the filename.

For unfamiliar uploads, automatic inference requires a database identifier with unique populated values and compatible identifier/value evidence; rows with blank lookup values are excluded. Additional field proposals use headers and evidence from the same identified records. Names alone and blank or repeated campaign values are insufficient. Unknown or ambiguous layouts need attention, and unsupported fields remain **NOT CHECKED**. Recognized profiles retain their mappings when values are wrong; the selected lookup stays fixed for the whole file.

For local command-line checks with the same browser behavior, run:

```powershell
.\.venv\Scripts\python.exe scripts\check_files.py --auto --database "..\AUTOCHECKER\PARKED.xlsx" --files "..\AUTOCHECKER\PARKED TEMPLATE.csv" --output "reports/PARKED_check_2026-11-03.xlsx"
.\.venv\Scripts\python.exe scripts\check_files.py --auto --database "..\AUTOCHECKER\LEGACY.xlsx" --files "..\AUTOCHECKER\LEGACY TEMPLATE.csv" --output "reports/LEGACY_check_2026-11-03.xlsx"
```

`--auto` cannot be combined with `--full-copy`, `--database-sheet`, `--database-key`, or `--file-key`. See [automatic matching in the README](README.md#new-file-and-database-layouts) for coverage and limitations.

## Deploy

1. Create a GitHub repository and add the source files above, including `streamlit_app.py`, `web_checker.py`, `checker.py`, and `auto_match.py`. Include `.streamlit/config.toml` so the dark theme and upload setting are applied.
2. Open [Streamlit Community Cloud](https://share.streamlit.io/) and select **Create app**.
3. Select your repository and its branch, normally `main`.
4. Set **Main file path** to **`streamlit_app.py`**.
5. In **Advanced settings**, choose **Python 3.13**, matching the version used for local verification. No secrets or system packages are required by this app.
6. Select **Deploy**. Community Cloud installs `requirements.txt` and starts the app.

These repository, entrypoint, and Python-version settings follow Streamlit's [official deployment guide](https://docs.streamlit.io/deploy/streamlit-community-cloud/deploy-your-app/deploy). See `requirements.txt` for the pinned package versions.

## Recover after a source update

Rows with blank database lookup values are automatically excluded. This includes DataGrid `Old I.C.` rows, without dropping accounts just because email or another non-key field is blank. The results show the skipped count, and the Excel report lists each excluded database source row. Campaign rows with blank or unknown keys remain row issues. Update `checker.py`, `auto_match.py`, `web_checker.py` and `streamlit_app.py` together; cached modules and upload detection are refreshed for this behavior.

Deploy `streamlit_app.py`, `web_checker.py`, `checker.py`, `auto_match.py`, and `cms_checker.py` together so the upload adapter and comparison rules use the same release. Re-upload the file pair after the update so old session results are cleared.

With **Automatic** selected, CIMB masterfiles use the `ACTIVE` worksheet when its account, email, name and placement headers are present. When all account keys are available, the campaign's `primary_key`, `email`, `name` and `PRODUCT` are compared with `LOAN ACCOUNT NO.`, `EMAIL ADDRESS`, `CUST_NAME` and `PLACEMENT` on one database row. A blank, scientific-notation or unknown account key selects email mode for the whole file: email, name and product must match the same database row, and account numbers are **NOT CHECKED**. Shared emails never establish a unique account. The app shows this scope above the results, and the report records the three checked fields and original account values. Other layouts and explicit account checks retain their account-based rules. See [CIMB checking in the README](README.md#cimb-email-files-and-masterfiles).

If `DataGrid.xlsx` from the 29 October CBS APD batch produces the database-header error, confirm the deployed branch includes the Excel dimension fix in `checker.py` and the updated `streamlit_app.py` and `web_checker.py`. That workbook reports a saved range of `A1:C1` even though it contains 37 columns. The fix reads the actual cells and excludes its verified totals footer, detecting 1,453 account records with `Old I.C.` as the key. Upload all four CBS APD CSVs again after updating the deployment. All 1,060 keys are found; email differences remain because the corresponding database Email cells are blank.

For the 30 October CBS PL recovery/write-off batch, upload `DataGrid(1).xlsx` and both CSVs. These exports use `primary_key` and leave `indexone_uid` entirely blank. The checker compares primary key, email, account number, customer name, and campaign bucket against the same database row. It discloses the unused secondary identifier as **NOT CHECKED** in the app and report. A partially populated secondary identifier is still checked on every row. The supplied recovery file has 81 matches and the write-off file has 393, with no differences across the five checked fields. Update the deployed branch with the optional-identifier change if these files show differences for every blank `indexone_uid`.

The entrypoint refreshes an older in-memory checker and upload adapter before using the current comparison rules. This handles a Cloud process that reruns the updated app while retaining modules from the previous release. Normal reruns preserve the loaded modules and current results. A comparison-version check also refreshes releases that already supported Debtor ID but used older customer-name or optional-identifier rules.

If Cloud still reports `cannot import name 'is_datagrid_pl_viber_blast'`, verify the app uses this repository's `main` branch and `streamlit_app.py`, then select **Manage app → ⋮ → Reboot app** and confirm **Reboot**. This clears the process memory and reloads the repository source. See Streamlit's [reboot instructions](https://docs.streamlit.io/deploy/streamlit-community-cloud/manage-your-app/reboot-your-app).

## Use the deployed app

1. Upload the database under **Add your databases**.
2. Upload multiple CSV or Excel files under **Add files to check**. Files with and without headers can be mixed. For the MSB or CBS PL email blast, upload the corresponding `DataGrid.xlsx` snapshot as the database; for the CBS APD email blast, upload `DataGrid (1).xlsx`.
3. Leave **Check mode** on **Automatic** to detect lookup columns and mappings. For any database or file with multiple sheets, choose a worksheet or leave its dropdown on **Automatic**. The detection summary shows each file's worksheet, header row, lookup column, and status. Expand detected field evidence for inferred layouts.
4. Select **Check files**. The app compares uploaded rows against the database and maps supported fields in Automatic mode. Campaign subsets are supported.
5. Read the compact pass/review results. Expand an individual file for its issues, row preview, or field coverage, then download the Excel report.

Choose **Manual** to pick the worksheet, header row and lookup column for each upload. The checker selects comparison fields from supported layouts and recognizable headers. Open **Comparison fields** to review or override those mappings. Every mapped value must match on the same database row. See the [manual check instructions](README.md#manual-checks).

Headers, lookup columns, and supported field mappings are detected automatically. Uploaded headers named `CHCODE`, `primary_key`, or `indexone_uid` can contain CHCODE, at any column position; keep the original header names. `FLOW_STAGE` identifies the file type, such as `NO_REPLY`, and is not compared to a database column. The database does not need a `FLOW_STAGE` header. Files with a detected lookup header and files without headers use their filenames when a stage is absent. A present stage must contain one consistent, nonblank value. **EXACT MATCH** means every uploaded row matches its database record across the mapped fields and its stage is valid. Files checked without a stage show **MAPPED ROWS MATCH** when all mapped values match. Other unmapped campaign fields are listed in the expanded field coverage and report.

DataGrid email blasts match their detected identifier to `Old I.C.` and compare both identifiers, email, name, and account number when populated. An entirely blank secondary identifier is disclosed as **NOT CHECKED** in automatic checks; the selected key is always required. If both `primary_key` and `indexone_uid` exist, the app uses the column with more values matching the uploaded database across all rows. Identical columns with matching keys use `primary_key`, including the SBF layout. Other ties or files with no matching keys retain the layout's usual choice: `primary_key` when `campaignbucket` is present, otherwise `indexone_uid` when available. A `CHCODE` header takes priority. `campaignbucket` is also compared with `Account Type` when that database column exists, giving CBS files six checked fields when both identifiers are populated and five when the secondary identifier is unused. Matching results show **MAPPED ROWS MATCH**; differing emails appear under **Issues** and in the report. Fields without a supported counterpart, such as `cc` and `bcc`, remain unchecked.

For `23-10-26 SBF PL EMAIL BLAST.csv`, the app detects `primary_key` as CHCODE. It also compares `financingnumber` with `Financing/Card No.` when that database field exists, giving six checked fields: both identifiers, email, name, account number, and financing number.

Files without headers include the first row as data. The checker selects a lookup by comparing distinct ID values across the blast columns and uses column B as the fallback when a multi-column file has zero matches. The report preserves original row numbers and values and marks other columns **NOT CHECKED**. The database still needs its column headers.

For the HSBC mobile blasts, add `HSBC DB as of Oct 23, 2026.xlsx` as the database and the Field and NEW ENDO workbooks as files to check. When FLOW_STAGE is absent, each `formatted mobile` is compared with `Mobile phone` for the same CHCODE. All five supported fields remain checked: phone, CHCODE, name, last name, and product type. In recognized HSBC layouts, leading `Mr./Ms.`, `Mr.`, and `Ms.` titles are ignored in last-name comparisons; the surname and suffixes still need to match. The app and report disclose this rule and preserve original values. Successful checks show **MAPPED ROWS MATCH**. Wrong or blank phone numbers show **DIFFERENT**, with expected values from the same account in the app and report. Equivalent Philippine mobile formats are normalized. Ordinary CHCODE phone files need a CHCODE lookup column and a supported database phone column; assignment templates and inferred layouts use their disclosed mappings. A present stage receives the usual validation and mapped account comparison.

For the 28 October HSBC SMS blasts, use `HSBC DB as of Oct 28, 2026(1).xlsx` with `28-10-26 HSBC SMS BLAST NEW ENDO.xlsx` and `28-10-26 HSBC SMS BLAST SMS II.xlsx`. They use the same account checks and last-name title rule. SMS II's additional Mobile column is also checked against the same account's Mobile phone.

For the SBF SALAD Viber blasts, add `DataGrid salad.xlsx` as the database and the Level 1, 3, and 5 CSVs as files to check. The app recognizes their full ten-column layout and matches `Phone` with `Last Called No.`, then checks `FullName` against `Name` on the same DataGrid row. Both fields must match to pass. The report lists unknown phones, blank phones, and changed names, along with the actual database lookup column. Other campaign fields, including `CHCode` and campaign amounts, remain **NOT CHECKED**. This format can omit FLOW_STAGE; other CHCODE layouts retain their account-based checks.

Question marks are ignored when comparing customer names in both uploaded and database rows. Original names remain in source rows and reports, and genuine name differences still require review.

For SALAD NEW ENDO email blasts, upload the `SALAD - 10282026.xlsx` endorsement workbook and the matching CSV. Its accountnumber is looked up in caseAccountNo; chname and email are compared with caseCustomerName and caseCustomerEmail on that same row. Agentcode is not compared with Collector, and blank legacy identifier columns remain unchecked. The source workbook is recognized by its caseNo, caseAccountNo, caseCustomerName, caseCustomerEmail, and Collector headers. Header rows are excluded, and campaign subsets are allowed.

For PL NEW ENDO email blasts, upload `REGULAR - 10282026.xlsx` and `28-10-26 SBF PL EMAIL BLAST NEW ENDO.csv`. The same account-number lookup and three field checks apply. Extra regular-workbook columns, including Level_Today and PRODUCT_TYPE, do not affect detection. Staff assignments remain unchecked.

In customer names, the replacement character `�` matches a corresponding `Ñ` or `ñ` at the same position on the same account. Every other character and mapped field must agree. It is not a wildcard for other letters, IDs, emails, or notes. Files with headers exclude the header row and preamble from account checks and totals; files without headers retain their first data row.

Replacing an uploaded database or file clears old results. Run the check again after changes. Files with errors are reported while other files continue. A database error must be corrected before a check can run.

The report includes all checked rows, individual cell differences, and field coverage. Browser previews show up to 500 rows at a time. Full database copy comparison remains available locally through the command-line `--full-copy` option. Explicit engine and command-line checks keep their existing FLOW_STAGE rules, including the full-copy stage requirement; the automatic app and command-line `--auto` allow an absent stage for detected layouts. See [README.md](README.md#command-line).

## Data lifecycle and limits

- Uploads are transferred to the Streamlit server and kept in that browser session. Inspection metadata, comparison results, and report bytes use session state rather than a global cache.
- Each check writes inputs into an isolated temporary directory and removes it when the check finishes or fails. Reports use uploaded filenames rather than server temporary paths.
- **Clear files** empties both upload panels and clears their results while keeping your check mode. Refreshing or disconnecting can also reset Streamlit session state; save your downloaded report if you need to keep it.
- The app has no database, external API calls, permanent upload storage, or configured login. App access is managed through your Community Cloud sharing settings.
- The database uploader uses Streamlit's largest supported size setting in `.streamlit/config.toml` (2,147,483,647 MiB). Available server memory determines which database files the checker can process. The **Files to check** uploader has a 200 MiB limit per file.

The database uploader inherits `server.maxUploadSize`. The **Files to check** uploader uses the `max_upload_size` argument. See the [`st.file_uploader` documentation](https://docs.streamlit.io/develop/api-reference/widgets/st.file_uploader).

## Run locally

```powershell
python -m pip install -r requirements.txt
python -m streamlit run streamlit_app.py
```

On Windows, double-click **Start Checker.bat** after installing dependencies. Its terminal must stay open while the app runs.

## Verify

```powershell
python -m unittest discover -s tests -v
```

Tests cover CHCODE matching, automatic header and lookup detection, assignment templates, unfamiliar identifiers, unnamed columns, ambiguous mappings, HSBC aliases, numeric/product conversions, duplicate columns, temporary-file cleanup, simultaneous filenames, upload errors, Streamlit previews, automatic and explicit CLI modes, report generation, upload replacement, and session reset. They use synthetic data. Actual file-picker uploads should also be tried once in the deployed browser app.
