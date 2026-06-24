# CSP Daily Dashboard Generator

Automated dashboard ecosystem for SBI BC Network CSP performance tracking — Circle 1A85, Eko Bharat Ventures Pvt Ltd.

## What it does

Generates **554+ HTML dashboards** from Excel data files:
- **539 individual CSP dashboards** — each CSP gets a private, token-secured permanent link
- **13 DC dashboards** — filtered view per District Coordinator
- **1 Admin circle dashboard** — full circle overview with all 491+ active CSPs

Each dashboard shows:
- FTD / MTD / LMTD transaction counts and GTV
- Focus product targets vs achievements (PMJDY, APY, PMJJBY, PMSBY, Passbook, mATM, RD, FD)
- DFS slab status, commission tracking, product-wise transaction breakdown
- Active / inactive CSP summary with inactivity breakdown

## Project Structure

```
├── generate_dashboards.py   # Main generator — run this daily
├── Generate Dashboards.bat  # One-click Windows runner + auto-upload
├── requirements.txt         # Python dependencies
├── .env.example             # Environment variable template
├── .gitignore
└── dashboards/              # Generated HTML output (git-ignored)
```

## Setup

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

### 2. Configure environment
```bash
cp .env.example .env
# Edit .env and fill in your CSP_TOKEN_SECRET and server details
```

### 3. Add data files (not included — confidential)
Place these files in the same folder as `generate_dashboards.py`:
```
Calling Sheet.xlsx                       # Main CSP data — update daily
BC Report - Full - 1A85 - APR-26.xlsx   # April BC report (static)
BC Report - Full - 1A85 - MAY-26.xlsx   # May BC report (static)
Transaction Jun'26.xlsx                  # June transactions — update daily
Transaction May'26.xlsx                  # May transactions (for LMTD)
```

### 4. Run
**Windows (recommended):**
```
Double-click Generate Dashboards.bat
```

**Command line:**
```bash
python generate_dashboards.py
```

## Using with your own data

This project is fully configurable — you don't need to touch the Python code.

### 1. Copy and edit `config.json`

```bash
cp config.json.example config.json
```

Open `config.json` and update the three sections:

**`org`** — your organization details:
```json
"org": {
  "circle": "2B12",
  "company": "My BC Partner Pvt Ltd",
  "network": "SBI BC Network"
}
```

**`months`** — the three months currently active (LMTD = 2 months ago, prev = last month, curr = this month):
```json
"months": {
  "lmtd_short": "May'26",
  "lmtd_full": "May 2026",
  "prev_short": "Jun'26",
  "prev_full": "June 2026",
  "curr_short": "Jul'26",
  "curr_short_alt": "July'26",
  "curr_full": "July 2026"
}
```

**`files`** — rename your data files or point to your actual file names:
```json
"files": {
  "calling_sheet": "Calling Sheet.xlsx",
  "bc_report_lmtd": "BC Report - Full - 2B12 - MAY-26.xlsx",
  "bc_report_prev": "BC Report - Full - 2B12 - JUN-26.xlsx",
  "txn_curr": "Transaction Jul'26.xlsx",
  "txn_prev": "Transaction Jun'26.xlsx"
}
```

### 2. Calling Sheet column headers

The `calling_sheet_headers` section maps logical names to the actual header text in your Excel file. Update these if your Calling Sheet uses different column names:

| Config key | What it maps to |
|---|---|
| `txn_count_prev` | Total transaction count for previous month |
| `txn_count_curr` | Total transaction count for current month |
| `matm_count_prev` | mATM transaction count for previous month |
| `matm_count_curr` | mATM transaction count for current month |
| `pb_count_prev` | Passbook printing count for previous month |
| `pb_count_curr` | Passbook printing count for current month |
| `mtd_lmtd_section` | Section header for LMTD achievements |
| `mtd_prev_section` | Section header for previous month MTD achievements |
| `mtd_curr_section` | Section header for current month MTD achievements |
| `ftd_curr_section` | Section header for current month FTD achievements |
| `comm_lmtd_short` | Commission column label for LMTD month |
| `comm_prev_short` | Commission column label for previous month |
| `comm_curr_target` | Commission target column label for current month |

### 3. Run

```
Double-click Generate Dashboards.bat
```

`config.json` is git-ignored so your org-specific settings stay local. Only `config.json.example` is committed to the repo.

## Security

- Each CSP dashboard URL has a token: `?t=XXXXXXXX`
- Token = `MD5(csp_code + CSP_TOKEN_SECRET)[:8]`
- Set `CSP_TOKEN_SECRET` in `.env` — never hardcode it or commit it
- The `.gitignore` blocks all `.xlsx` data files and `.env` from being committed

## Daily Workflow

1. Update `Calling Sheet.xlsx` with today's MTD/FTD data
2. Replace `Transaction Jun'26.xlsx` with today's export
3. Run `Generate Dashboards.bat`
4. Dashboards auto-upload to server (configure server in `.env`)

## Column Detection

All data columns are detected by **header name**, not position — so the generator won't break if columns are rearranged in the source Excel files.

## Environment Variables

| Variable | Description |
|---|---|
| `CSP_TOKEN_SECRET` | Secret salt for dashboard URL tokens (required) |
| `SERVER_HOST` | Upload server IP/hostname |
| `SERVER_PORT` | SSH port |
| `SERVER_USER` | SSH username |
| `SERVER_PATH` | Remote path for dashboards |
| `SERVER_PASS` | SSH password (consider using key-based auth) |

## Tech Stack

- **Python 3.10+** — generation engine
- **openpyxl / pandas / xlrd** — Excel data reading
- **Pure HTML/CSS/JS** — zero framework dashboards, no CDN dependency
- **Chart.js** — GTV trend charts
- **pscp (PuTTY)** — secure upload to Linux server

## License

Internal project — Eko Bharat Ventures Pvt Ltd / SBI BC Network.
