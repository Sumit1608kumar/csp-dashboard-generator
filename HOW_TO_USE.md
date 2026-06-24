# How to Use — CSP Daily Dashboard Generator

This document explains how to set up and run the CSP Daily Dashboard Generator for your own organization. No programming knowledge is required for daily use — just update your Excel files and double-click a batch file.

---

## Table of Contents

1. [What You Need (Prerequisites)](#1-what-you-need-prerequisites)
2. [First-Time Setup](#2-first-time-setup)
3. [Configuring for Your Organization](#3-configuring-for-your-organization)
4. [Preparing Your Data Files](#4-preparing-your-data-files)
5. [Running the Generator](#5-running-the-generator)
6. [Daily Workflow (After Setup)](#6-daily-workflow-after-setup)
7. [Monthly Rollover (Changing Active Month)](#7-monthly-rollover-changing-active-month)
8. [Uploading to a Web Server](#8-uploading-to-a-web-server)
9. [Troubleshooting](#9-troubleshooting)
10. [File Reference](#10-file-reference)

---

## 1. What You Need (Prerequisites)

Before you begin, make sure you have the following installed on your Windows PC:

| Requirement | Download |
|---|---|
| Python 3.10 or higher | https://python.org/downloads |
| Git (optional, for cloning) | https://git-scm.com |
| PuTTY (optional, for auto-upload) | https://putty.org |

> **Tip:** During Python installation, check the box that says **"Add Python to PATH"** — this is important.

---

## 2. First-Time Setup

Follow these steps only once when setting up on a new computer.

### Step 1 — Get the project files

Either clone from GitHub:
```
git clone https://github.com/YOUR_USERNAME/csp-daily-dashboard.git
cd csp-daily-dashboard
```

Or download the ZIP from GitHub and extract it to a folder like:
```
C:\CSP Dashboard\
```

### Step 2 — Install Python libraries

Open Command Prompt, navigate to the project folder, and run:
```
pip install -r requirements.txt
```

This installs: `openpyxl`, `pandas`, `xlrd`, `python-dotenv`, `gtts`

### Step 3 — Create your config files

**Copy the example config files and rename them:**

In File Explorer, go to the project folder and:
- Copy `config.json.example` → rename copy to `config.json`
- Copy `.env.example` → rename copy to `.env`

Or in Command Prompt:
```
copy config.json.example config.json
copy .env.example .env
```

You will edit both files in the next step.

---

## 3. Configuring for Your Organization

Open `config.json` in Notepad (or any text editor). It has four sections to fill in.

### Section 1 — `org` (Organization Details)

```json
"org": {
  "circle": "1A85",
  "company": "Eko Bharat Ventures Pvt Ltd",
  "network": "SBI BC Network"
}
```

| Field | What to put here |
|---|---|
| `circle` | Your circle code (e.g., `"2B12"`, `"3C07"`) — appears in all dashboard headers |
| `company` | Your BC partner company name — appears in dashboard footer |
| `network` | Network name — usually `"SBI BC Network"` |

### Section 2 — `months` (Active Months)

This tells the generator which three months are currently active:
- **LMTD** = two months ago (Last Month To Date — for comparison)
- **Prev** = last month (fully completed)
- **Curr** = current month (data updated daily)

```json
"months": {
  "lmtd_short": "Apr'26",
  "lmtd_full": "April 2026",
  "prev_short": "May'26",
  "prev_full": "May 2026",
  "curr_short": "Jun'26",
  "curr_short_alt": "June'26",
  "curr_full": "June 2026"
}
```

> **Note:** `curr_short` and `curr_short_alt` are both short labels for the current month — some Excel columns use the abbreviated form (`Jun'26`) and others use the slightly longer form (`June'26`). Both should refer to the same month.

**Example for July 2026:**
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

### Section 3 — `files` (Data File Names)

```json
"files": {
  "calling_sheet": "Calling Sheet.xlsx",
  "bc_report_lmtd": "BC Report - Full - 1A85 - APR-26.xlsx",
  "bc_report_prev": "BC Report - Full - 1A85 - MAY-26.xlsx",
  "txn_curr": "Transaction Jun'26.xlsx",
  "txn_prev": "Transaction May'26.xlsx"
}
```

Either rename your data files to match these names, or update these values to match your actual file names.

| Field | File description |
|---|---|
| `calling_sheet` | Main CSP register — updated daily |
| `bc_report_lmtd` | BC commission report for LMTD month — static once month ends |
| `bc_report_prev` | BC commission report for previous month — static |
| `txn_curr` | Current month transaction export — replaced daily |
| `txn_prev` | Previous month transaction file — used for LMTD comparison |

### Section 4 — `calling_sheet_headers` (Column Names in Calling Sheet)

This maps the exact column header text in your Calling Sheet to what the generator looks for. If your Calling Sheet already uses the default headers shown in `config.json.example`, you do not need to change anything here.

Only update this section if your Calling Sheet uses different column header names than the defaults.

### Configuring `.env` (Security & Server Settings)

Open `.env` in Notepad and fill in:

```
CSP_TOKEN_SECRET=any_random_string_you_choose
SERVER_HOST=192.168.1.100
SERVER_PORT=22
SERVER_USER=ubuntu
SERVER_PATH=/var/www/html/dashboards
SERVER_PASS=your_server_password
```

| Variable | Description |
|---|---|
| `CSP_TOKEN_SECRET` | A secret key used to secure dashboard URLs. Choose any random string — keep it private. Never share this. |
| `SERVER_HOST` | IP address or hostname of your web server (leave blank to skip auto-upload) |
| `SERVER_PORT` | SSH port — usually `22` |
| `SERVER_USER` | SSH username on the server |
| `SERVER_PATH` | Folder path on the server where dashboards will be uploaded |
| `SERVER_PASS` | SSH password for the server |

> **Security note:** `.env` and `config.json` are git-ignored. They will never be accidentally uploaded to GitHub.

---

## 4. Preparing Your Data Files

All data files must be placed **in the same folder** as `generate_dashboards.py`.

### Calling Sheet (`Calling Sheet.xlsx`)

This is the main data source. It must have **two header rows** at the top:
- **Row 1** — section headers (e.g., `"MTD Achievement June'26"`, `"FTD Achievement June'26"`)
- **Row 2** — individual column headers (e.g., `"PMJJBY"`, `"PMSBY"`, `"PMJDY"`)
- **Row 3 onwards** — one row per CSP

Required column headers (Row 2) — the generator detects these by name:

| Column | Header text |
|---|---|
| CSP Code | `CSP Code` |
| CSP Name | `CSP Name` |
| Gender | `Gender` |
| Mobile | `Mobile Number` |
| Category | `CSP Category` |
| RM Name | `Relationship Manager` |
| District | `District` |
| Branch Code | `Branch Code` |
| Branch Name | `Branch Name` |
| State | `State` |
| Circle | `Circle (LHO)` |
| DC Name | `District Coordinator` |
| Terminal Status | `Terminal Status` |
| Terminal Remarks | `Terminal Remarks` |
| Txn Count (Prev Month) | e.g., `Total Transaction Count May'26` |
| Txn Count (Curr Month) | e.g., `Total Transaction Count June'26` |
| May Commission | `May'26` (under section `CSP Commission`) |
| Jun Commission Target | `Jun'26 Target` |
| MTD Achievements | Under section headers `MTD Achievement Apr'26`, `MTD Achievement May'26`, `MTD Achievement June'26` |
| FTD Achievements | Under section header `FTD Achievement June'26` |
| Average Balance | `Avg Balance`, `Total Accounts`, `Total Balance` |
| Monthly Targets | `PMJJBY Monthly`, `PMSBY Monthly`, `PMJDY Monthly`, `APY Monthly`, `RD Monthly`, `FD Monthly`, `Passbook Monthly`, `mATM Transaction Monthly` |

### BC Reports (`BC Report Apr.xlsx`, `BC Report May.xlsx`)

These are the SBI BC commission reports. They should contain:
- One row per CSP with their CSP code and product-wise commission breakdown
- Sheet name: `Summary` or the first sheet
- Includes AEPS, IMPS, NEFT, PMJDY, APY, PMJJBY, PMSBY columns

These files are **static** — they don't change once a month ends.

### Transaction Files (`Transaction Jun'26.xlsx`, `Transaction May'26.xlsx`)

These are daily transaction exports. The generator accepts two formats:

**Format 1 — "Txn" sheet** (older format):
- Sheet name: `Txn`
- Columns: `CSP New Code`, `Type of Transaction`, `Amount`, `Status`, `Date`

**Format 2 — "Success" sheet** (newer format):
- Sheet name: `Success`
- Columns: `CSP Code New`, `New Date`, `Type of Transaction`, `Amount`

The generator auto-detects which format is present.

---

## 5. Running the Generator

### Option A — Double-click (recommended)

Simply double-click `Generate Dashboards.bat` in File Explorer.

The window will show progress. Generation takes **5–15 minutes** depending on your PC speed and number of CSPs.

Do **not** close the window until it says "Dashboards generated successfully!"

### Option B — Command line

Open Command Prompt in the project folder and run:
```
python generate_dashboards.py
```

### What gets generated

After a successful run, the `dashboards\` folder will contain:
- `index.html` — Admin index of all CSPs
- `circle_dashboard.html` — Admin overview dashboard
- `dc_DCNAME.html` — One dashboard per District Coordinator
- `CSPCODE_XYZ.html` — One dashboard per CSP (e.g., `1A850247_AKS.html`)

Each CSP dashboard has a secure URL with a token:
```
http://your-server/dashboards/1A850247_AKS.html?t=a3f8bc12
```

The token is unique per CSP and prevents anyone from accessing another CSP's dashboard by guessing the URL.

---

## 6. Daily Workflow (After Setup)

Once the first-time setup is done, the daily process is:

1. **Update Calling Sheet** — fill in today's MTD/FTD data for the current month in `Calling Sheet.xlsx`
2. **Replace transaction file** — copy today's transaction export (rename it to match `txn_curr` in your config)
3. **Double-click `Generate Dashboards.bat`**
4. **Wait 5–15 minutes** for generation to complete
5. Dashboards auto-upload to the server if `SERVER_HOST` is configured in `.env`

> **To force regeneration of a specific dashboard** — delete the corresponding `.html` file from `dashboards\`. The generator skips files that already exist (size > 0). Delete `circle_dashboard.html` and all `dc_*.html` files too if you want the admin views refreshed (the .bat file does this automatically).

---

## 7. Monthly Rollover (Changing Active Month)

At the start of each new month, do the following **once**:

### Step 1 — Update `config.json`

Shift the months forward. For example, when July starts:

```json
"months": {
  "lmtd_short": "May'26",       // was prev_short last month
  "lmtd_full": "May 2026",
  "prev_short": "Jun'26",       // was curr_short last month
  "prev_full": "June 2026",
  "curr_short": "Jul'26",       // new current month
  "curr_short_alt": "July'26",
  "curr_full": "July 2026"
}
```

### Step 2 — Update `files` in `config.json`

```json
"files": {
  "bc_report_lmtd": "BC Report - Full - 2B12 - MAY-26.xlsx",  // previous prev
  "bc_report_prev": "BC Report - Full - 2B12 - JUN-26.xlsx",  // previous curr
  "txn_curr": "Transaction Jul'26.xlsx",                       // new current
  "txn_prev": "Transaction Jun'26.xlsx"                        // previous curr
}
```

### Step 3 — Update `calling_sheet_headers` in `config.json`

Update the month-specific header names to match the new column headers in your Calling Sheet.

### Step 4 — Delete all generated dashboards

```
del /f /q dashboards\*.html
```

Then run `Generate Dashboards.bat` as usual.

---

## 8. Uploading to a Web Server

### Automatic upload (recommended)

If `SERVER_HOST` is set in `.env`, the batch file will auto-upload using `pscp` (PuTTY's secure copy tool).

Make sure PuTTY is installed at `C:\Program Files\PuTTY\pscp.exe`.

The server needs a web server (Nginx or Apache) serving the uploaded folder. A basic Nginx config:

```nginx
server {
    listen 80;
    server_name your.server.ip;
    root /path/to/dashboards;
    index index.html;
    location / {
        try_files $uri $uri/ =404;
    }
}
```

### Manual upload (WinSCP)

If auto-upload is not configured, upload the `dashboards\` folder manually using WinSCP:
1. Connect to your server via SFTP
2. Navigate to your target directory
3. Drag and drop the `dashboards\` folder

---

## 9. Troubleshooting

### "Python not found"
- Reinstall Python and make sure to check **"Add Python to PATH"** during installation
- Restart Command Prompt after installing

### "Missing openpyxl" or similar
```
pip install -r requirements.txt
```

### "Calling Sheet.xlsx not found"
- Make sure the file is in the same folder as `generate_dashboards.py`
- Check the file name matches exactly (including spacing and `.xlsx` extension)

### "Transaction Jun'26.xlsx not found"
- The generator will try fuzzy matching — if the file name is slightly different (extra apostrophe, space), it will find it automatically
- Check `txn_curr` in `config.json` matches your actual file name

### Dashboard shows wrong month labels
- Update the `months` section in `config.json` for the current active month

### Dashboard shows 0 for transactions / GTV
- Check that the transaction file sheet name is either `Txn` or `Success`
- Check that the date column contains valid date values (not empty or text)
- Check that the CSP code column header matches one of: `CSP New Code`, `CSP Code New`, `CSP Code`, `KO ID`

### Dashboard shows "Access Denied"
- The URL token is wrong — the CSP may be accessing the wrong URL
- Tokens are based on `CSP_TOKEN_SECRET` — if you change the secret, all tokens change and all URLs need to be redistributed

### Generation is slow
- Normal speed: ~2–5 seconds per CSP
- For 539 CSPs: 10–15 minutes total
- Close other applications during generation to free up RAM

---

## 10. File Reference

| File | Purpose | Edit when |
|---|---|---|
| `config.json` | Your org settings, month config, file names | First setup + every month rollover |
| `.env` | Secret key + server credentials | First setup |
| `Calling Sheet.xlsx` | Main CSP data | Daily |
| `Transaction Jun'26.xlsx` | Current month transactions | Daily |
| `Transaction May'26.xlsx` | Previous month transactions | Monthly rollover |
| `BC Report Apr.xlsx` | LMTD commission data | Monthly rollover |
| `BC Report May.xlsx` | Previous month commission data | Monthly rollover |
| `generate_dashboards.py` | Generator code | Only if customizing |
| `Generate Dashboards.bat` | Windows one-click runner | Rarely |
| `config.json.example` | Config template (committed to Git) | Never |
| `.env.example` | Env template (committed to Git) | Never |
| `dashboards/` | Generated output | Delete to force regeneration |

---

*For issues or questions, raise a GitHub Issue on the repository.*
