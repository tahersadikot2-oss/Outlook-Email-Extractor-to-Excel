# Outlook Email Exporter

[![CI](https://github.com/<YOUR-USERNAME>/outlook-email-exporter/actions/workflows/ci.yml/badge.svg)](https://github.com/<YOUR-USERNAME>/outlook-email-exporter/actions)

Export emails from the desktop **Microsoft Outlook** app to a formatted Excel workbook, filtered by date and folder.

## Features

- Filter by start date (and optional end date)
- Choose any default folder: inbox, sent, drafts, deleted, outbox, junk
- Resolves real SMTP addresses for internal Exchange senders (no `/O=EXCHANGELABS/...` strings)
- Safe for Excel: strips illegal characters and truncates text over the cell limit
- Timezone-safe dates, plus the original Outlook timestamp preserved
- Formatted output: frozen header, filters, sensible column widths
- `--no-body` mode for smaller, more private exports

## Requirements

- Windows with classic desktop Outlook installed and signed in
  (the "New Outlook" does not expose the COM API)
- Python 3.9+

## Install

```bash
git clone https://github.com/<YOUR-USERNAME>/outlook-email-exporter.git
cd outlook-email-exporter
python -m venv .venv
.venv\Scripts\activate
pip install -e .
```

## Usage

```bash
# Inbox from 1 April 2024 onwards (the original behaviour)
outlook-export --start-date 2024-04-01 -o D:\Python\Outlook_Emails_April_2024_Onwards.xlsx

# Sent items in a date range, without bodies
outlook-export --folder sent --start-date 2024-04-01 --end-date 2024-07-01 --no-body -o sent.xlsx

# Also works as a module
python -m outlook_exporter --help
```

| Option | Description | Default |
|---|---|---|
| `--start-date` | Earliest received date (`YYYY-MM-DD`) | `2024-04-01` |
| `--end-date` | Exclusive upper bound | none |
| `-o, --output` | Output `.xlsx` path | `Outlook_Emails.xlsx` |
| `--folder` | `inbox`, `sent`, `drafts`, `deleted`, `outbox`, `junk` | `inbox` |
| `--no-body` | Don't export message bodies | off |
| `--max-body-chars` | Truncate long text | `32000` |
| `-v` | Verbose logging | off |

### Output columns

`Date`, `Original_Outlook_Timestamp`, `Sender`, `Email`, `Subject`, `Body`, `Attachments` (count)

## Privacy warning

Exports contain real email content. The `.gitignore` excludes `*.xlsx` and `*.csv`; never commit exports, and think before sharing them.

## Development

```bash
pip install -e ".[dev]"
ruff check .
pytest
```

Tests use fake mail objects, so they run without Outlook.

## Project layout

```
src/outlook_exporter/
    cli.py             argument parsing / entry point
    config.py          ExportConfig dataclass
    outlook_client.py  Outlook COM access (Windows only)
    exporter.py        filtering, extraction, Excel writing
tests/                 pytest suite
.github/workflows/     CI (Windows)
```

## License

MIT
