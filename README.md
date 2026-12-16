# ReferenceKeysReport

Validates the reference key fields (reference key 1 and 3) of general ledger postings exported from SAP and emails the findings to the people responsible for each posting.

## What it does

- Exports general ledger line items from SAP (`FAGLL03H`, two saved variants) for a date range.
- Flags postings with empty reference keys, with a malformed third-party value in reference key 3, and with ledger accounts that are not in a master list.
- Builds a consolidated Excel workbook (summary pivot plus one sheet per finding type, with the source data and the master).
- Splits the findings by posting user and emails each person only their own rows, plus a consolidated email to the report owner.

## How it works

- SAP GUI Scripting through `win32com` to log in, run the transaction, apply a variant and export to Excel.
- pandas to cross the exports with a master workbook and build the pivot and per-finding sheets; openpyxl to format the result as Excel tables.
- Outlook automation through COM to send the consolidated and the per-user emails; recipients come from a mail master workbook.
- Each stage can be switched on or off from constants or command line flags, and a lock file avoids two bots using SAP and Outlook at the same time.
- Structured logging with a timeline log, an error log and a local fallback when the network log folder fails.

## Tech stack

Python, pandas, openpyxl, pywin32 (SAP GUI Scripting, Outlook COM), psutil, tkinter/tkcalendar, python-dotenv

## Project structure

```
src/
  main.py                   Main flow: download, cross, split, send
test/
  test_maestra_correos.py   Sanity check of the mail master (duplicates, empty addresses)
mapping/                    Master workbook, sheet "Cuentas" (not versioned)
mail_master/                "Maestra correos.xlsx", sheet "Correos" (not versioned)
input/ output/ temp/ logs/  Created at runtime (not versioned)
```

## Setup

Windows with SAP GUI (scripting enabled) and Outlook is required.

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
```

Edit `.env` with your own values. SAP credentials are read from `SAP_USER` and `SAP_PASSWORD`.

Create these local files (they are ignored by git):

- `mapping/<any name>.xlsx` with a sheet `Cuentas` and a column `Cuenta de mayor` (list of valid ledger accounts). The latest file in the folder is used.
- `mail_master/Maestra correos.xlsx` with a sheet `Correos` and the columns `USUARIO RED` and `CORREO`.

## Usage

```
python src/main.py
python src/main.py --download-rev-clav-ref --no-send-mails --fecha-inicial 01/01/2026 --fecha-final 31/01/2026
python test/test_maestra_correos.py
```

The flags `--ingresar-fecha`, `--download-rev-clav-ref`, `--download-rev-ivades`, `--generate-final-report`, `--generate-temporal-files` and `--send-mails` override the constants at the top of `src/main.py` (use `--no-<flag>` to disable one). Mail recipients in the code are placeholders; set your own before enabling `--send-mails`.

## Note

This is a sanitized portfolio version of an internal automation I built at work. Company names, endpoints, credentials and data were replaced with placeholders, so it will not run against the original systems as-is.

## Author

Miguel Angel Gonzalez Higuita
