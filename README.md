# Kendo Email Finder

A Windows desktop application for finding personal email addresses from
LinkedIn profile URLs. It uses Python, PySide6, SQLite checkpoints, and Excel
workbooks. The application has three sections: Dashboard, API Management, and
Settings. Dashboard is the primary workspace and contains the complete Excel
input, processing, output, activity interface, and application information
footer.

**Developed & Maintained by Manish Kumar**

The Dashboard includes the animated “Cat feeling love emotions/expression.
Emoji/sticker animation” by Abdul Latif, from LottieFiles. It is distributed
under the Lottie Simple License; see
[`assets/licenses/Lottie-Simple-License.txt`](assets/licenses/Lottie-Simple-License.txt).

## Requirements

- Windows 10 or later
- Python 3.10 or later for running from source
- Windows Credential Manager for secure API-key storage

The Python dependencies are listed in `requirements.txt`. They include PySide6,
pandas, openpyxl, xlrd, keyring, requests, and PyInstaller.

## Run from source

From the project directory:

```powershell
python -m pip install -r requirements.txt
python main.py
```

## API key setup

In **API Management**, add a key manually or import keys from an Excel workbook
with an `apikey` column. The full key is stored using the Windows Credential
Manager backend provided by `keyring`; application settings store only
non-secret metadata. There is no plaintext fallback. Newly added keys remain
**Not Verified** until a real lookup response updates their status.

Key management and application startup do not make Kendo API requests. The
application makes a request only after the user selects **Start** in the
Dashboard workspace. Each lookup uses the Kendo personal-email endpoint and
can consume credits when a match is found. No work-email lookup or separate
key-validation request is made.

## Excel input and processing

The Dashboard workspace supports `.xlsx` and `.xls` input when the
corresponding installed reader is available. Select a worksheet and LinkedIn
URL column; the app validates sample values, reports blank, invalid, and
duplicate URLs, and processes valid profile URLs only. Duplicate skipping is
enabled by default. The source workbook is read without modification. Result
workbooks preserve source columns, so worksheets with API-key-labeled columns
are rejected before processing; do not include credentials in other source
columns either.

To process:

1. Select the input workbook, worksheet, and LinkedIn URL column.
2. Select an output `.xlsx` path.
3. Add a usable API key in API Management.
4. Review the selected rows and configuration, then explicitly click **Start**
   to send requests.

The output preserves the selected source columns for each processed profile
and appends `Private Email`, `Remaining Credit`, and `Status`. Existing output
files require confirmation before they are replaced.

HTTP 403 and 405 mark a key invalid or out of credit and retry the same profile
with the next usable saved key. HTTP 429 follows the reference backoff schedule
(5, 10, 20, 40, and 80 seconds); if the limit persists, the profile can be
retried by resuming. HTTP 410 is checkpointed for retry after 24 hours. The
retry becomes eligible when the user resumes after that wait; it is not
automatically scheduled by a timer. Network and server failures are recorded
as errors rather than as “Not Found.”

## Resume and application data

Processing checkpoints are stored in `processing.sqlite3` under Qt's
per-user `AppLocalDataLocation`. API-key metadata is stored in the user's
application settings; credentials remain in Windows Credential Manager.
Default result workbooks are saved in the same per-user application data
location. These locations are outside the installation directory and remain
available when the application is upgraded.

Result workbooks are atomically refreshed after every five processed profiles
and when processing pauses or stops. To resume, reopen the same input workbook,
choose the same worksheet, column, duplicate policy, and output path, and
select **Resume** when the saved checkpoint is detected. The checkpoint
identity includes the input path, size, and modification time; changing the
source file or processing configuration starts a distinct job. A due HTTP 410
retry also requires the user to select **Resume**.

The application does not currently write persistent log files. The Dashboard
Recent Activity panel displays a bounded in-session event list and does not
show API keys or returned email values.

## Build a Windows executable

Install the requirements, then build the one-file GUI executable with the
maintained PyInstaller spec:

```powershell
python -m pip install -r requirements.txt
python -m PyInstaller --clean --noconfirm KendoEmailFinder.spec
```

The executable is written to `dist\KendoEmailFinder.exe`. The spec includes the
QSS/assets and the dynamic Excel and Windows keyring modules. Credentials,
user settings, checkpoints, and output workbooks are not bundled.

## Known limitations and security note

- A live Kendo API test is not part of automated testing. Use only a small
  user-selected workbook (2–5 genuine LinkedIn URLs) and click **Start**
  explicitly when ready; live requests and credit consumption have not been
  verified here.
- Windows Credential Manager must be available to the current Windows user.
  If it is unavailable, the application reports an error and does not store
  credentials insecurely.
- Excel data is loaded into memory for analysis; very large workbooks can
  require significant memory.
- `main_kendo.py` is retained as a read-only reference, not the application
  entry point. Its legacy console output can display full keys; do not use it
  for normal processing or share its terminal output. The packaged app starts
  from `main.py` and does not bundle the reference script.

The application version is maintained in `app/core/config.py`.
