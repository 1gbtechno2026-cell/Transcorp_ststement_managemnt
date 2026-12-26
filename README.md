# Transcorp Statement Downloader

A desktop app that logs in to the Transcorp card portal (https://cards.transcorpint.com/login) for many mobile numbers. It downloads each statement for your chosen dates and puts all the transactions into one Excel file.

## Folder structure

```
Transcorp_statment/
├── release/                     ← give this folder to users
│   ├── TranscorpStatement.exe       the app (works on its own)
│   ├── portal_config.json           optional: overrides the built-in portal settings
│   └── accounts_template.csv        accounts file to fill in
├── desktop_app.py               app entry point (window + command-line mode)
├── app/                         Python source
│   ├── downloader.py                portal login, kit/date filter, download, parallel windows
│   ├── extractor.py                 reads statement PDFs → Excel
│   ├── hide_windows.py              keeps browser windows off the taskbar
│   ├── default_config.py            built-in portal settings
│   ├── parser.py, statement.py, pdf.py   CSV/Excel → PDF statement (web version)
│   ├── main.py, static/             web version (uvicorn app.main:app)
│   └── config.py                    PDF branding
├── config/
│   ├── portal_config.json           portal settings (copied into release/ by the build)
│   └── portal_config.example.json
├── templates/accounts_template.csv
├── samples/sample_transactions.csv
├── scripts/build_exe.bat        builds release\TranscorpStatement.exe
├── extras/pdf_converter/        earlier stand-alone PDF → Excel converter (its logic is now in app/extractor.py)
├── requirements.txt
└── README.md
```

## Use it

1. Open `release\TranscorpStatement.exe`. The first run on a new PC downloads its browser engine (about 150 MB, one time only).
2. Click **Upload Excel / CSV** and pick your accounts file. **Template** saves a blank one:

   | mobile_number | password | kit_number |
   |---|---|---|
   | 9876543210 | ******** | *(blank = first kit)* |

3. Pick the period: *This month*, *Last month*, *Last 3 / 6 months*, *This financial year*, or your own From/To dates.
4. Choose the output folder and the number of parallel windows (3 recommended). Then click **Start download**.

Each account's status updates live: Done, No data or Failed (with the reason). Failed accounts get a screenshot in `<output>\_errors\`.

**Output:**
- `Transcorp_Statements_<from>_<to>.xlsx`
  - **Transactions** sheet: every transaction from every account.
  - **Summary** sheet: one row per account.
- Switch on **Also save PDF statements** to keep the PDFs as well.

The portal blocks headless browsers, so the app uses normal Chrome windows kept off-screen and out of the taskbar.

## Keep the accounts file safe

The accounts file holds passwords. Keep it on this PC only and don't email or share it. The app never saves passwords.

## Run on a schedule (optional)

```
TranscorpStatement.exe --cards D:\accounts.xlsx --out D:\Statements --preset "Last month"
TranscorpStatement.exe --cards D:\accounts.xlsx --out D:\Statements --from 01-10-2026 --to 31-10-2026 --parallel 3 --pdf
```

With these options no window opens, and a log is written to `<out>\run_log.txt`.

## Troubleshooting

- **The app doesn't start:** see `%LOCALAPPDATA%\TranscorpStatement\error.log`.
- **Windows says "Windows protected your PC":** click *More info → Run anyway*.
- **If Transcorp changes the website:** edit `release\portal_config.json`, which overrides the built-in settings.
  - Login: `#mobileTab` → `#businessId` → `#checkCustomer` → `#yapCode` → `#validatePasscode`. Success = the page goes to `/home`.
  - Statement: kit `#txnByEntity` → `#fromDate` / `#toDate` (YYYY-MM-DD) → VIEW `#getTransactionBtn` → `#downloadStatement`.

## Developers

```
pip install -r requirements.txt
python -m playwright install chromium
python desktop_app.py            # run from source
scripts\build_exe.bat            # build release\TranscorpStatement.exe
```

When running from source, the app reads `portal_config.json` from the project root if one is there. Otherwise it uses the built-in settings in `app/default_config.py`, which match `config/portal_config.json`.
