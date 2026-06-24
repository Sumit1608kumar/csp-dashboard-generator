#!/usr/bin/env python3
"""
CSP Daily Dashboard Generator
Run this script whenever new data files are placed in the folder.
Generates individual HTML dashboards per CSP + an admin index.
"""

import os, sys, json, base64, math, re, hashlib
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from datetime import date, timedelta, datetime
from io import BytesIO
from collections import defaultdict

try:
    import openpyxl
except ImportError:
    sys.exit("Missing openpyxl. Run: pip install openpyxl --break-system-packages")
try:
    import xlrd
except ImportError:
    sys.exit("Missing xlrd. Run: pip install xlrd --break-system-packages")
try:
    from gtts import gTTS
    GTTS_OK = True
except ImportError:
    GTTS_OK = False
    print("WARNING: gTTS not found. Voice notes will be disabled.")

# ── Paths ────────────────────────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR  = os.path.join(BASE_DIR, "dashboards")
CACHE_DIR = os.path.join(BASE_DIR, "voice_cache")
os.makedirs(OUT_DIR,   exist_ok=True)


# ── Config (from environment — set in .env or system env vars) ────────────
# Copy .env.example to .env and fill in your values before running.
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass  # python-dotenv optional — set env vars manually if not installed

# ── Config (from config.json) ──────────────────────────────────────────────
def _load_cfg():
    path = os.path.join(BASE_DIR, "config.json")
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    example = os.path.join(BASE_DIR, "config.json.example")
    if os.path.exists(example):
        print("  INFO: config.json not found, using config.json.example defaults.")
        with open(example, encoding="utf-8") as f:
            return json.load(f)
    return {}

_CFG = _load_cfg()
_ORG  = _CFG.get("org", {})
_MON  = _CFG.get("months", {})
_FILES= _CFG.get("files", {})
_HDRS = _CFG.get("calling_sheet_headers", {})

# Org labels
CIRCLE_CODE   = _ORG.get("circle",  "1A85")
COMPANY_NAME  = _ORG.get("company", "Eko Bharat Ventures Pvt Ltd")
NETWORK_NAME  = _ORG.get("network", "SBI BC Network")

# Month labels
LMTD_SHORT  = _MON.get("lmtd_short",     "Apr'26")
LMTD_FULL   = _MON.get("lmtd_full",      "April 2026")
PREV_SHORT  = _MON.get("prev_short",      "May'26")
PREV_FULL   = _MON.get("prev_full",       "May 2026")
CURR_SHORT  = _MON.get("curr_short",      "Jun'26")
CURR_SHORT2 = _MON.get("curr_short_alt",  "June'26")
CURR_FULL   = _MON.get("curr_full",       "June 2026")

# File names
FILE_CALLING   = _FILES.get("calling_sheet",  "Calling Sheet.xlsx")
FILE_BC_LMTD   = _FILES.get("bc_report_lmtd", f"BC Report - Full - {CIRCLE_CODE} - APR-26.xlsx")
FILE_BC_PREV   = _FILES.get("bc_report_prev",  f"BC Report - Full - {CIRCLE_CODE} - MAY-26.xlsx")
FILE_TXN_CURR  = _FILES.get("txn_curr",        "Transaction Jun'26.xlsx")
FILE_TXN_PREV  = _FILES.get("txn_prev",        "Transaction May'26.xlsx")

# Calling sheet header names
H_TXN_PREV    = _HDRS.get("txn_count_prev",    f"Total Transaction Count {PREV_SHORT}")
H_TXN_CURR    = _HDRS.get("txn_count_curr",    f"Total Transaction Count {CURR_SHORT2}")
H_MATM_PREV   = _HDRS.get("matm_count_prev",   f"mATM Transaction Count {PREV_SHORT}")
H_MATM_CURR   = _HDRS.get("matm_count_curr",   f"mATM Transaction Count {CURR_SHORT2}")
H_PB_PREV     = _HDRS.get("pb_count_prev",     f"Passbook printing count {PREV_SHORT}")
H_PB_CURR     = _HDRS.get("pb_count_curr",     f"Passbook printing count {CURR_SHORT2}")
H_MTD_LMTD    = _HDRS.get("mtd_lmtd_section",  f"MTD Achievement {LMTD_SHORT}")
H_MTD_PREV    = _HDRS.get("mtd_prev_section",   f"MTD Achievement {PREV_SHORT}")
H_MTD_CURR    = _HDRS.get("mtd_curr_section",   f"MTD Achievement {CURR_SHORT2}")
H_FTD_CURR    = _HDRS.get("ftd_curr_section",   f"FTD Achievement {CURR_SHORT2}")
H_COMM_LMTD   = _HDRS.get("comm_lmtd_short",    LMTD_SHORT)
H_COMM_PREV   = _HDRS.get("comm_prev_short",     PREV_SHORT)
H_COMM_TGT    = _HDRS.get("comm_curr_target",    f"{CURR_SHORT} Target")

EXCEL_EPOCH = date(1899, 12, 30)

def xl_date(serial):
    try: return EXCEL_EPOCH + timedelta(days=int(serial))
    except: return None

def safe_f(v, default=0.0):
    if v is None: return default
    try: return float(v)
    except: return default

def safe_i(v, default=0):
    return int(safe_f(v, default))

def safe_s(v, default=""):
    return str(v).strip() if v not in (None, "") else default

def fmt_inr(v):
    v = abs(float(v))
    if v >= 1e7: return f"₹{v/1e7:.1f}Cr"
    if v >= 1e5: return f"₹{v/1e5:.2f}L"
    if v >= 1e3: return f"₹{v/1e3:.1f}K"
    return f"₹{v:.0f}"

def pct(num, den):
    return round(num / den * 100) if den else 0

def fmt_date(dt, fmt):
    """strftime wrapper — replaces %-d (Linux) with day integer for cross-platform."""
    result = fmt.replace("%-d", str(dt.day))
    return dt.strftime(result)

def get_initials(name):
    """Get uppercase initials from CSP name. e.g. 'Abhimanyu Kumar Singh' -> 'AKS'"""
    import re
    words = re.findall(r"[A-Za-z]+", str(name))
    return "".join(w[0].upper() for w in words if w) or "X"

def csp_filename(code, name):
    """Generate filename like 1A850247_AKS.html"""
    return f"{code}_{get_initials(name)}.html"

# ── 1. Load Calling Sheet ────────────────────────────────────────────────
def _build_col_map(ws):
    """
    Build {key: col_index} from the two header rows of the Calling Sheet.
    Row 1 = section headers (e.g. "Targets June", "MTD Achievement Apr'26").
    Row 2 = individual column headers (e.g. "PMJJBY Monthly", "PMJJBY").

    Keys stored:
      - sub_header alone  (when globally unique across all row-2 cells)
      - "Section|SubHeader"  (always stored, for precise access when ambiguous)
      - "SubHeader#0", "#1", ...  (occurrence-indexed fallback)

    This means adding/removing columns in Excel never breaks the mapping —
    only the header text matters, not the position.
    """
    all_rows = list(ws.iter_rows(min_row=1, max_row=2, values_only=True))
    row1, row2 = all_rows[0], all_rows[1]

    # Forward-fill section headers from row 1
    sections = []
    cur = ""
    for v in row1:
        if v is not None:
            cur = safe_s(v)
        sections.append(cur)

    # Count occurrences of each sub-header to detect duplicates
    sub_count = {}
    for v in row2:
        if v is None: continue
        k = safe_s(v).replace('\n', ' ').strip()
        sub_count[k] = sub_count.get(k, 0) + 1

    col_map = {}
    seen = {}
    for i, v in enumerate(row2):
        if v is None: continue
        sub = safe_s(v).replace('\n', ' ').strip()
        sec = sections[i] if i < len(sections) else ""

        # Store section-qualified key (always)
        col_map[f"{sec}|{sub}"] = i

        # Store plain sub-header only when globally unique
        if sub_count[sub] == 1:
            col_map[sub] = i

        # Store occurrence-indexed key
        n = seen.get(sub, 0)
        col_map[f"{sub}#{n}"] = i
        seen[sub] = n + 1

    return col_map


def load_calling_sheet():
    path = os.path.join(BASE_DIR, FILE_CALLING)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb["Sheet1"]

    col_map = _build_col_map(ws)

    # Print detected column positions for key fields (helps debug future shifts)
    _key_fields = [
        "PMJJBY Monthly", "PMSBY Monthly", "PMJDY Monthly", "APY Monthly",
        f"{H_MTD_LMTD}|PMJJBY", f"{H_MTD_PREV}|PMJJBY",
        f"{H_MTD_CURR}|PMJJBY", f"{H_FTD_CURR}|PMJJBY",
        f"{H_FTD_CURR}|Passbook Printing", "Passbook Printing#3",
        "Passbook Printing#2", "Passbook Printing#1", "Passbook Printing",
    ]
    print("  [ColMap] Key column positions:")
    for k in _key_fields:
        idx = col_map.get(k)
        print(f"    {k!r:50s} -> col {idx}")

    rows = list(ws.iter_rows(min_row=3, values_only=True))

    def _rv(row, *keys):
        """Get first matching value from row by trying keys in order."""
        for k in keys:
            idx = col_map.get(k)
            if idx is not None and idx < len(row):
                return row[idx]
        return None

    def rs(row, *keys): return safe_s(_rv(row, *keys))
    def ri(row, *keys): return safe_i(_rv(row, *keys))
    def rf(row, *keys): return safe_f(_rv(row, *keys))

    csps = []
    for row in rows:
        if not row[0]: continue
        _term = rs(row, "Terminal Remarks").strip().lower()
        if _term == "deleted": continue

        csp = dict(
            code        = rs(row, "CSP Code"),
            name        = rs(row, "CSP Name"),
            gender      = rs(row, "Gender"),
            mobile      = rs(row, "Mobile Number"),
            category    = rs(row, "CSP Category"),
            rm          = rs(row, "Relationship Manager"),
            district    = rs(row, "District"),
            branch_code = rs(row, "Branch Code"),
            branch_name = rs(row, "Branch Name"),
            state       = rs(row, "State"),
            circle      = rs(row, "Circle (LHO)"),
            dc          = rs(row, "District Coordinator"),
            term_status = rs(row, "Terminal Status"),
            term_remarks= rs(row, "Terminal Remarks"),
            # transaction counts
            txn_may     = ri(row, H_TXN_PREV),
            txn_jun     = ri(row, H_TXN_CURR),
            matm_may    = ri(row, H_MATM_PREV),
            matm_jun    = ri(row, H_MATM_CURR),
            pb_may      = ri(row, H_PB_PREV),
            pb_jun      = ri(row, H_PB_CURR),
            # commission — section-qualified to avoid duplicates across income rows
            comm_mar    = rf(row, "CSP Commission|March'26", "March'26#0"),
            comm_apr    = rf(row, f"CSP Commission|{H_COMM_LMTD}",   f"{H_COMM_LMTD}#0"),
            comm_may    = rf(row, f"CSP Commission|{H_COMM_PREV}",   f"{H_COMM_PREV}#0"),
            comm_jun_tgt= rf(row, H_COMM_TGT, f"CSP Commission|{H_COMM_TGT}"),
            # infra
            matm_status = rs(row, "mATM Status (Yes/No)").upper() in ("YES","Y","1","TRUE"),
            pb_printer  = rs(row, "Passbook Printer Status").upper() in ("YES","Y","1","TRUE"),
            handheld    = rs(row, "Handheld Device").upper() in ("YES","Y","1","TRUE"),
            # avg balance
            total_accts = ri(row, "Total Accounts"),
            total_bal   = rf(row, "Total Balance"),
            avg_bal     = rf(row, "Avg Balance"),
            deposit_need= rf(row, "Amount to be deposited (for eligiblity/higher slab)"),
            ab_message  = rs(row, "Message"),
            priority    = rs(row, "Priority"),
            # monthly targets (header names include "Monthly" suffix — globally unique)
            tgt_matm    = ri(row, "mATM Transaction Monthly"),
            tgt_rekyc   = ri(row, "ReKYC Monthly"),
            tgt_pmjjby  = ri(row, "PMJJBY Monthly"),
            tgt_pmsby   = ri(row, "PMSBY Monthly"),
            tgt_pmjdy   = ri(row, "PMJDY Monthly"),
            tgt_apy     = ri(row, "APY Monthly"),
            tgt_pb      = ri(row, "Passbook Monthly"),
            tgt_dfs_slab= rs(row, "DFS Slab Target"),
            tgt_inop    = ri(row, "Inoperative Activation"),
            tgt_lead    = ri(row, "Loan Lead Gen Monthly"),
            tgt_rd      = ri(row, "RD Monthly"),
            tgt_fd      = ri(row, "FD Monthly"),
            # Apr MTD — section-qualified (sub-headers like "PMJJBY" repeat 4×)
            apr_pmjjby  = ri(row, f"{H_MTD_LMTD}|PMJJBY",  "PMJJBY#0"),
            apr_pmsby   = ri(row, f"{H_MTD_LMTD}|PMSBY",   "PMSBY#0"),
            apr_apy     = ri(row, f"{H_MTD_LMTD}|APY",     "APY#0"),
            apr_pmjdy   = ri(row, f"{H_MTD_LMTD}|PMJDY",   "PMJDY#0"),
            apr_slab    = rs(row, f"{H_MTD_LMTD}|Slab",    "Slab#0"),
            # May MTD
            may_pmjjby  = ri(row, f"{H_MTD_PREV}|PMJJBY",  "PMJJBY#1"),
            may_pmsby   = ri(row, f"{H_MTD_PREV}|PMSBY",   "PMSBY#1"),
            may_apy     = ri(row, f"{H_MTD_PREV}|APY",     "APY#1"),
            may_pmjdy   = ri(row, f"{H_MTD_PREV}|PMJDY",   "PMJDY#1"),
            may_slab    = rs(row, f"{H_MTD_PREV}|Slab",    "Slab#1"),
            # Jun MTD
            jun_pmjjby  = ri(row, f"{H_MTD_CURR}|PMJJBY",  "PMJJBY#2"),
            jun_pmsby   = ri(row, f"{H_MTD_CURR}|PMSBY",   "PMSBY#2"),
            jun_apy     = ri(row, f"{H_MTD_CURR}|APY",     "APY#2"),
            jun_pmjdy   = ri(row, f"{H_MTD_CURR}|PMJDY",   "PMJDY#2"),
            jun_slab    = rs(row, f"{H_MTD_CURR}|Slab",    "Slab#2"),
            # Jun FTD
            ftd_pmjjby  = ri(row, f"{H_FTD_CURR}|PMJJBY",  "PMJJBY#3"),
            ftd_pmsby   = ri(row, f"{H_FTD_CURR}|PMSBY",   "PMSBY#3"),
            ftd_apy     = ri(row, f"{H_FTD_CURR}|APY",     "APY#3"),
            ftd_pmjdy   = ri(row, f"{H_FTD_CURR}|PMJDY",   "PMJDY#3"),
            ftd_pb      = ri(row, f"{H_FTD_CURR}|Passbook Printing", f"FTD Achievement {CURR_SHORT}|Passbook Printing", "Passbook Printing#0", "Passbook Printing"),
        )
        csps.append(csp)
    return csps

# ── 2. Load Transactions ─────────────────────────────────────────────────
MATM_TYPES = {"ATM Onus Withdrawal","ATM Offus Withdrawal","ATM DEPOSIT","ATM FUNDSTRANSFER"}

def _date_str_to_serial(date_str):
    """Convert date string like '01-06-2026 11:17:40 AM' to Excel serial number."""
    try:
        from datetime import datetime
        dt = datetime.strptime(str(date_str).strip()[:10], "%d-%m-%Y")
        return (dt.date() - EXCEL_EPOCH).days
    except:
        return None

def _txn_col_map(df, sheet_type):
    """Map standard internal names to actual column headers (case-insensitive partial match)."""
    cols = {c.strip().lower(): c for c in df.columns}
    def find(candidates):
        # Exact match first, then partial
        for cand in candidates:
            if cand.lower() in cols:
                return cols[cand.lower()]
        for cand in candidates:
            for k, actual in cols.items():
                if cand.lower() in k:
                    return actual
        return None
    if sheet_type == "txn":
        return {
            "ttype":  find(["type of transaction","transaction type","ttype"]),
            "amt":    find(["amount","amt"]),
            "status": find(["status"]),
            "date":   find(["date"]),          # exact "Date" before "Transaction Date & Time"
            "csp":    find(["csp new code","csp code","csp"]),
        }
    else:  # success sheet
        return {
            "csp":      find(["csp code new","csp new code","csp code","ko id","csp"]),
            "date_str": find(["new date","transaction date","date"]),
            "ttype":    find(["type of transaction","transaction type"]),
            "amt":      find(["amount","amt"]),
        }

def _find_txn_file(fname):
    """Find transaction file by exact name first, then by glob pattern."""
    exact = os.path.join(BASE_DIR, fname)
    if os.path.exists(exact):
        return exact
    import glob
    stem = fname.replace(".xlsx", "").rstrip("'").rstrip(" ")
    pattern = os.path.join(BASE_DIR, stem + "*.xlsx")
    matches = glob.glob(pattern)
    if matches:
        print(f"  INFO: '{fname}' not found, using '{os.path.basename(matches[0])}'")
        return matches[0]
    return exact  # return original so caller shows proper error

def load_transactions(fname):
    """Returns (per_csp_dict, max_date_serial, daily_agg_dict) using pandas for speed."""
    import pandas as pd
    path = _find_txn_file(fname)
    if not os.path.exists(path):
        print(f"  WARN: {fname} not found")
        return {}, 0, {}

    import openpyxl as _ox
    _wb = _ox.load_workbook(path, read_only=True)
    _sheets = _wb.sheetnames
    _wb.close()

    # Detect format: old format has "Txn" sheet; new format has "Success"/"Failed" sheets
    if "Txn" in _sheets:
        df = pd.read_excel(path, sheet_name="Txn", header=0, engine="openpyxl")
        cm = _txn_col_map(df, "txn")
        df = df.rename(columns={cm["ttype"]:"ttype", cm["amt"]:"amt", cm["status"]:"status",
                                 cm["date"]:"date", cm["csp"]:"csp"})
        def _txn_date_to_serial(v):
            if v is None: return None
            if isinstance(v, (int, float)): return int(v)
            try:
                import datetime as _dt
                if hasattr(v, 'date'): v = v.date()
                if isinstance(v, _dt.date):
                    return (v - EXCEL_EPOCH).days
            except: pass
            return _date_str_to_serial(v)
        df["date"] = df["date"].apply(_txn_date_to_serial)
        df["date"] = pd.to_numeric(df["date"], errors="coerce")
        df["amt"]  = pd.to_numeric(df["amt"].astype(str).str.replace(",","",regex=False).str.strip(), errors="coerce").fillna(0)
        df["csp"]  = df["csp"].astype(str).str.strip()
        df["ttype"]= df["ttype"].astype(str).str.strip()
        succ = df[df["status"] == "Success"].copy()
    else:
        _sheet = "Success" if "Success" in _sheets else _sheets[0]
        df = pd.read_excel(path, sheet_name=_sheet, header=0, engine="openpyxl")
        cm = _txn_col_map(df, "success")
        df = df.rename(columns={cm["csp"]:"csp", cm["date_str"]:"date_str",
                                 cm["ttype"]:"ttype", cm["amt"]:"amt"})
        df["csp"]   = df["csp"].astype(str).str.strip()
        df["ttype"] = df["ttype"].astype(str).str.strip()
        df["amt"]   = pd.to_numeric(df["amt"].astype(str).str.replace(",","",regex=False).str.strip(), errors="coerce").fillna(0)
        df["date"]  = df["date_str"].apply(_date_str_to_serial)
        df["date"]  = pd.to_numeric(df["date"], errors="coerce")
        succ = df.copy()

    max_d = int(succ["date"].max()) if not succ["date"].isna().all() else 0
    succ["is_matm"] = succ["ttype"].isin(MATM_TYPES)
    succ["is_ftd"]  = (succ["date"] == max_d)

    csp_data = {}
    for csp, g in succ.groupby("csp"):
        ftd = g[g["is_ftd"]]
        by_type = {}
        for tt, tg in g.groupby("ttype"):
            by_type[tt] = {"count": len(tg), "gtv": float(tg["amt"].sum())}
        csp_data[csp] = {
            "mtd_count":  len(g),
            "mtd_gtv":    float(g["amt"].sum()),
            "ftd_count":  len(ftd),
            "ftd_gtv":    float(ftd["amt"].sum()),
            "mtd_matm":   int(g["is_matm"].sum()),
            "ftd_matm":   int(ftd["is_matm"].sum()),
            "by_type":    by_type,
        }

    daily_agg = {}
    for d_num, dg in succ.groupby("date"):
        daily_agg[int(d_num)] = {"count": len(dg), "gtv": float(dg["amt"].sum())}

    return csp_data, max_d, daily_agg

def load_lmtd(fname, min_serial, max_serial):
    """Load LMTD window from May transactions using pandas for speed."""
    import pandas as pd
    path = _find_txn_file(fname)
    if not os.path.exists(path): return {}
    try:
        import openpyxl as _ox
        _wb = _ox.load_workbook(path, read_only=True)
        _sheet = "Txn" if "Txn" in _wb.sheetnames else _wb.sheetnames[0]
        _wb.close()
        df = pd.read_excel(path, sheet_name=_sheet, header=0, engine="openpyxl")
        cm = _txn_col_map(df, "txn")
        df = df.rename(columns={cm["ttype"]:"ttype", cm["amt"]:"amt", cm["status"]:"status",
                                 cm["date"]:"date", cm["csp"]:"csp"})
        df = df[df["status"] == "Success"].copy()
        # Convert date to Excel serial — pandas may auto-parse as datetime
        def _to_serial(v):
            if isinstance(v, (int, float)): return int(v)
            try:
                import datetime
                if hasattr(v, 'date'): v = v.date()
                if isinstance(v, datetime.date):
                    return (v - EXCEL_EPOCH).days
            except: pass
            return None
        df["date"] = df["date"].apply(_to_serial)
        df["date"] = pd.to_numeric(df["date"], errors="coerce")
        df = df[(df["date"] >= min_serial) & (df["date"] <= max_serial)]
        df["csp"] = df["csp"].astype(str).str.strip()
        df["amt"] = pd.to_numeric(df["amt"].astype(str).str.replace(",","",regex=False).str.strip(), errors="coerce").fillna(0)
        df["is_matm"] = df["ttype"].isin(MATM_TYPES)
        grp = df.groupby("csp")
        result = {}
        for csp, g in grp:
            result[csp] = {
                "count": len(g),
                "gtv":   float(g["amt"].sum()),
                "matm":  int(g["is_matm"].sum()),
            }
        return result
    except Exception as e:
        print(f"  WARN lmtd pandas error: {e}, falling back to openpyxl")
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        _sn = "Txn" if "Txn" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[_sn]
        result = defaultdict(lambda: {"count":0,"gtv":0.0,"matm":0})
        headers = None
        for row in ws.iter_rows(values_only=True):
            if headers is None:
                headers = {str(v).strip().lower(): i for i, v in enumerate(row) if v}
                i_ttype  = next((headers[k] for k in headers if "type of transaction" in k or k=="ttype"), 3)
                i_amt    = next((headers[k] for k in headers if "amount" in k), 6)
                i_status = next((headers[k] for k in headers if "status" in k), 8)
                i_date   = next((headers[k] for k in headers if k=="date"), 10)
                i_csp    = next((headers[k] for k in headers if "csp" in k), 11)
                continue
            if not row[0]: continue
            if safe_s(row[i_status]) != "Success": continue
            d = row[i_date]
            if not isinstance(d,(int,float)): continue
            if not (min_serial <= d <= max_serial): continue
            csp = safe_s(row[i_csp])
            result[csp]["count"] += 1
            result[csp]["gtv"]   += safe_f(row[i_amt])
            if safe_s(row[i_ttype]) in MATM_TYPES: result[csp]["matm"] += 1
        return dict(result)

# ── 3. Load BC Reports ───────────────────────────────────────────────────
def load_bc_report(fname):
    path = os.path.join(BASE_DIR, fname)
    if not os.path.exists(path): return {}
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb["CSP Wise Transaction Type Wise"]
    result = defaultdict(lambda: {"total":0.0,"products":{}})
    headers = None
    i_csp, i_prod, i_ntxns, i_comm = 3, 5, 6, 7
    for row in ws.iter_rows(values_only=True):
        if headers is None:
            headers = {str(v).strip().lower(): i for i, v in enumerate(row) if v}
            i_csp   = next((headers[k] for k in headers if "csp code" in k), 3)
            i_prod  = next((headers[k] for k in headers if "transaction type" in k), 5)
            i_ntxns = next((headers[k] for k in headers if "num txn" in k or "avg bal" in k), 6)
            i_comm  = next((headers[k] for k in headers if "commission" in k), 7)
            continue
        if not row[i_csp]: continue
        csp     = safe_s(row[i_csp])
        product = safe_s(row[i_prod])
        ntxns   = safe_f(row[i_ntxns])
        comm    = safe_f(row[i_comm])
        result[csp]["total"] += comm
        p = result[csp]["products"]
        if product not in p:
            p[product] = {"commission":0.0,"txns":0.0}
        p[product]["commission"] += comm
        p[product]["txns"]       += ntxns
    return dict(result)

# ── 4. Load Passbook XLS ─────────────────────────────────────────────────
def load_passbook():
    files = sorted([
        f for f in os.listdir(BASE_DIR)
        if f.startswith("Passbook_Print") and f.endswith(".xls")
    ])
    result = {}  # csp_code -> max_count_seen
    for fname in files:
        path = os.path.join(BASE_DIR, fname)
        try:
            wb = xlrd.open_workbook(path)
            ws = wb.sheet_by_index(0)
            for i in range(3, ws.nrows):
                row = ws.row_values(i)
                if not row[3]: continue
                csp   = str(row[3]).strip()
                count = int(row[6]) if row[6] else 0
                result[csp] = max(result.get(csp,0), count)
        except Exception as e:
            print(f"  WARN passbook {fname}: {e}")
    return result

# ── 5. Load Customer Status (PMJDY account openings) ────────────────────
def load_customer_status():
    files = sorted([
        f for f in os.listdir(BASE_DIR)
        if f.startswith("Customer_Status") and f.endswith(".xls")
    ])
    result = {}
    for fname in files:
        path = os.path.join(BASE_DIR, fname)
        try:
            wb = xlrd.open_workbook(path)
            ws = wb.sheet_by_name("BCCustomerStatus")
            for i in range(5, ws.nrows):
                row = ws.row_values(i)
                if not row[1]: continue
                csp = str(row[1]).strip()
                acc = int(row[3]) if row[3] else 0  # No of Accounts Opened
                result[csp] = result.get(csp,0) + acc
        except Exception as e:
            print(f"  WARN customer_status {fname}: {e}")
    return result

# ── 6. Voice Note Generation ─────────────────────────────────────────────
DFS_LABELS = {
    "Slab-1":"Slab Ek - बारह सौ रुपये प्रति माह",
    "Slab-2":"Slab Do - पंद्रह सौ रुपये प्रति माह",
    "Slab-3":"Slab Teen - अठारह सौ रुपये प्रति माह",
    "Slab-4":"Slab Char - बाईस सौ रुपये प्रति माह",
    "Super Slab":"Super Slab - पाँच हज़ार रुपये प्रति माह",
    "No Slab":"कोई Slab नहीं",
    "—":"अभी तक उपलब्ध नहीं",
}

PRODUCT_HINDI = {
    "PMJDY":"पी एम जे डी वाय",
    "APY":"ए पी वाय",
    "PMJJBY":"पी एम जे जे बी वाय",
    "PMSBY":"पी एम एस बी वाय",
    "RD":"आर डी",
    "FD":"एफ डी",
}

def build_voice_script(c, jun_txn, lmtd_txn):
    name    = c["name"]
    slab    = DFS_LABELS.get(c["jun_slab"], c["jun_slab"] or "उपलब्ध नहीं")
    pmjdy_p = pct(c["jun_pmjdy"], c["tgt_pmjdy"]) if c["tgt_pmjdy"] else 0
    apy_p   = pct(c["jun_apy"],   c["tgt_apy"])   if c["tgt_apy"]   else 0
    pmjjby_p= pct(c["jun_pmjjby"],c["tgt_pmjjby"])if c["tgt_pmjjby"]else 0
    pmsby_p = pct(c["jun_pmsby"], c["tgt_pmsby"]) if c["tgt_pmsby"] else 0
    avg_ach = (pmjdy_p + apy_p + pmjjby_p + pmsby_p) / 4
    mtd_count= jun_txn.get("mtd_count",0)
    mtd_gtv  = jun_txn.get("mtd_gtv",0)

    # Action items
    actions = []
    if c["tgt_pmjdy"] and c["jun_pmjdy"] < c["tgt_pmjdy"]:
        actions.append(f"पी एम जे डी वाय में {c['tgt_pmjdy']-c['jun_pmjdy']} और खाते खोलें")
    if c["tgt_apy"] and c["jun_apy"] < c["tgt_apy"]:
        actions.append(f"ए पी वाय में {c['tgt_apy']-c['jun_apy']} और नामांकन करें")
    if c["tgt_pmjjby"] and c["jun_pmjjby"] < c["tgt_pmjjby"]:
        actions.append(f"पी एम जे जे बी वाय में {c['tgt_pmjjby']-c['jun_pmjjby']} और नामांकन करें")
    if c["tgt_pmsby"] and c["jun_pmsby"] < c["tgt_pmsby"]:
        actions.append(f"पी एम एस बी वाय में {c['tgt_pmsby']-c['jun_pmsby']} और नामांकन करें")
    if not actions:
        actions.append("बहुत अच्छा प्रदर्शन! सभी लक्ष्य पूर्ण हैं")

    action_text = ", और ".join(actions[:3])

    script = f"""नमस्कार {name} जी,

आपका {CURR_FULL} का प्रदर्शन अपडेट उपलब्ध है।

इस माह फोकस उत्पादों में आपकी औसत उपलब्धि {avg_ach:.0f} प्रतिशत है।

पी एम जे डी वाय में आपने {c['jun_pmjdy']} खाते खोले, लक्ष्य {c['tgt_pmjdy']} है।
ए पी वाय में {c['jun_apy']} नामांकन, लक्ष्य {c['tgt_apy']} है।
पी एम जे जे बी वाय में {c['jun_pmjjby']} नामांकन, लक्ष्य {c['tgt_pmjjby']} है।
पी एम एस बी वाय में {c['jun_pmsby']} नामांकन, लक्ष्य {c['tgt_pmsby']} है।

आपकी डी एफ एस Incentive Slab Status — {slab} है।

आपका कुल एम टी डी व्यवसाय — कुल लेनदेन {mtd_count} तथा कुल राशि {fmt_inr(mtd_gtv)} है।

कृपया अपने लक्ष्य प्राप्त करने के लिए {action_text}।

धन्यवाद। {COMPANY_NAME} की ओर से आपको शुभकामनाएं।"""

    return script

def get_voice_audio(script, csp_code):
    """Generate or return cached Hindi voice audio as base64 string."""
    if not GTTS_OK:
        return None
    key = hashlib.md5(script.encode()).hexdigest()
    cache_path = os.path.join(CACHE_DIR, f"{csp_code}_{key[:8]}.mp3")
    if os.path.exists(cache_path):
        with open(cache_path,"rb") as f:
            return base64.b64encode(f.read()).decode()
    try:
        tts = gTTS(text=script, lang="hi", slow=False)
        buf = BytesIO()
        tts.write_to_fp(buf)
        audio_bytes = buf.getvalue()
        with open(cache_path,"wb") as f:
            f.write(audio_bytes)
        return base64.b64encode(audio_bytes).decode()
    except Exception as e:
        print(f"  WARN gTTS failed for {csp_code}: {e}")
        return None

# ── 7. HTML Generator ────────────────────────────────────────────────────

def slab_to_level(slab_str):
    """Returns 0–5 numeric level for DFS slab."""
    s = str(slab_str).strip().lower()
    if "super" in s: return 5
    m = re.search(r'\d', s)
    return int(m.group()) if m else 0

def build_dfs_info(c):
    """Compute DFS slab from Jun MTD achievements using 3-of-4 rule."""
    ach = {
        "pmjdy": c["jun_pmjdy"],
        "pmjjby": c["jun_pmjjby"],
        "pmsby": c["jun_pmsby"],
        "apy": c["jun_apy"],
    }
    SLABS = [
        (1, {"pmjdy":8,  "pmjjby":12, "pmsby":20, "apy":3},  1200),
        (2, {"pmjdy":10, "pmjjby":14, "pmsby":25, "apy":4},  1500),
        (3, {"pmjdy":12, "pmjjby":16, "pmsby":30, "apy":5},  1800),
        (4, {"pmjdy":14, "pmjjby":18, "pmsby":35, "apy":6},  2200),
        (5, {"pmjdy":30, "pmjjby":50, "pmsby":100,"apy":15}, 5000),
    ]
    cur = 0
    for slab_n, thresholds, incentive in SLABS:
        qualified = sum(1 for k,v in thresholds.items() if ach[k] >= v)
        if qualified >= 3:
            cur = slab_n
    # Use calling sheet slab if available (more authoritative)
    cs_slab = slab_to_level(c["jun_slab"])
    cur = cs_slab if cs_slab > 0 else cur
    return cur, SLABS

def status_badge(pct_val):
    if pct_val >= 100: return "pg","On Track ✓"
    if pct_val >= 60:  return "pa","In Progress"
    return "pr","Needs Focus"

def color_pct(p):
    if p >= 100: return "#10B981"
    if p >= 60:  return "#F59E0B"
    return "#EF4444"

def build_top_products(comm_data, top_n=6):
    if not comm_data:
        return []
    products = comm_data.get("products", {})
    sorted_p = sorted(products.items(), key=lambda x: x[1]["commission"], reverse=True)
    total    = max(comm_data.get("total", 0.001), 0.001)
    out = []
    for name, d in sorted_p[:top_n]:
        if d["commission"] == 0: continue
        out.append({"name": name[:35], "commission": d["commission"],
                    "txns": d["txns"], "pct": round(d["commission"]/total*100,1)})
    return out

def generate_html(c, gen_date, ftd_date_str, max_d_serial,
                  jun_txn, lmtd_data, daily_jun,
                  apr_bc, may_bc, voice_b64, voice_script, csp_num, total_csps, token=''):

    code        = c["code"]
    name        = c["name"]
    category    = c["category"]
    district    = c["district"]
    state       = c["state"]
    rm          = c["rm"]
    branch_code = c["branch_code"]
    branch_name = c["branch_name"]
    matm_s      = "Yes" if c["matm_status"]  else "No"
    pb_s        = "Yes" if c["pb_printer"]   else "No"
    hh_s        = "Yes" if c["handheld"]     else "No"
    term_status = c["term_status"]

    ftd_date = xl_date(max_d_serial)
    ftd_disp = fmt_date(ftd_date, "%-d %b") if ftd_date else ftd_date_str
    mtd_disp = f"1–{ftd_date.day} {ftd_date.strftime('%b')} {ftd_date.year}" if ftd_date else "Jun 2026"
    lmtd_disp= (f"1–{ftd_date.day} May {ftd_date.year}") if ftd_date else PREV_FULL

    # --- DFS ---
    cur_slab, SLABS = build_dfs_info(c)
    dfs_incentive = 0
    for n,t,inc in SLABS:
        if n == cur_slab: dfs_incentive = inc; break
    dfs_label = f"Slab-{cur_slab} (₹{dfs_incentive:,}/mo)" if cur_slab>0 else "No Slab Achieved"
    dfs_class = "s-done" if cur_slab>0 else "s-todo"

    # --- Focus products ---
    def _tgt(t, last_may, factor=0.15):
        if t and t > 0: return int(t), ""
        d = max(1, round(last_may * factor)) if last_may > 0 else 1
        return d, "*"

    t_pmjdy, m_pmjdy   = _tgt(c["tgt_pmjdy"],  c["may_pmjdy"])
    t_apy,   m_apy     = _tgt(c["tgt_apy"],    c["may_apy"])
    t_pmjjby,m_pmjjby  = _tgt(c["tgt_pmjjby"], c["may_pmjjby"])
    t_pmsby, m_pmsby   = _tgt(c["tgt_pmsby"],  c["may_pmsby"])

    def _bt_count(by_type, *keys):
        return sum(by_type.get(k, {}).get("count", 0) for k in keys)
    jun_rd = _bt_count(jun_txn.get("by_type",{}), "RD Account","RD OPEN","RD open","RD")
    jun_fd = _bt_count(jun_txn.get("by_type",{}), "STDR open","STDR OPEN","STDR")
    may_rd = int(round(may_bc.get("products",{}).get("RD OPEN",{}).get("txns",0))) if may_bc else 0
    may_fd = int(round(may_bc.get("products",{}).get("STDR OPEN",{}).get("txns",0))) if may_bc else 0
    apr_rd = int(round(apr_bc.get("products",{}).get("RD OPEN",{}).get("txns",0))) if apr_bc else 0
    apr_fd = int(round(apr_bc.get("products",{}).get("STDR OPEN",{}).get("txns",0))) if apr_bc else 0
    t_rd,  m_rd  = _tgt(0, may_rd)
    t_fd,  m_fd  = _tgt(0, may_fd)

    all_fps = [
        {"n":"PMJDY",  "tgt":t_pmjdy,  "mark":m_pmjdy,  "mtd":c["jun_pmjdy"],  "ftd":c["ftd_pmjdy"],
         "apr":c["apr_pmjdy"],  "may":c["may_pmjdy"],  "hindi":"पी एम जे डी वाय", "unit":"खाते"},
        {"n":"APY",    "tgt":t_apy,    "mark":m_apy,    "mtd":c["jun_apy"],    "ftd":c["ftd_apy"],
         "apr":c["apr_apy"],    "may":c["may_apy"],    "hindi":"ए पी वाय", "unit":"नामांकन"},
        {"n":"PMJJBY", "tgt":t_pmjjby, "mark":m_pmjjby, "mtd":c["jun_pmjjby"], "ftd":c["ftd_pmjjby"],
         "apr":c["apr_pmjjby"], "may":c["may_pmjjby"], "hindi":"पी एम जे जे बी वाय", "unit":"नामांकन"},
        {"n":"PMSBY",  "tgt":t_pmsby,  "mark":m_pmsby,  "mtd":c["jun_pmsby"],  "ftd":c["ftd_pmsby"],
         "apr":c["apr_pmsby"],  "may":c["may_pmsby"],  "hindi":"पी एम एस बी वाय", "unit":"नामांकन"},
        {"n":"RD",     "tgt":t_rd,     "mark":m_rd,     "mtd":jun_rd,           "ftd":0,
         "apr":apr_rd,           "may":may_rd,           "hindi":"आर डी", "unit":"खाते"},
        {"n":"FD",     "tgt":t_fd,     "mark":m_fd,     "mtd":jun_fd,           "ftd":0,
         "apr":apr_fd,           "may":may_fd,           "hindi":"एफ डी", "unit":"खाते"},
    ]
    if c.get("pb_printer"):
        t_pb, m_pb = _tgt(c.get("tgt_pb",0), c.get("may_pb",0) or 0)
        all_fps.append({"n":"Passbook","tgt":t_pb,"mark":m_pb,"mtd":c.get("pb_jun",0),"ftd":c.get("ftd_pb",0),
                        "apr":c.get("apr_pb",0) or 0,"may":c.get("may_pb",0) or 0,
                        "hindi":"पासबुक","unit":"प्रिंट"})
    if c.get("matm_status"):
        lmtd_matm = lmtd_data.get("matm",0)
        t_matm, m_matm = _tgt(c.get("tgt_matm",0), lmtd_matm)
        all_fps.append({"n":"mATM","tgt":t_matm,"mark":m_matm,"mtd":c.get("matm_jun",0),"ftd":jun_txn.get("ftd_matm",0),
                        "apr":0,"may":lmtd_matm,"hindi":"एम ए टी एम","unit":"लेनदेन"})
    fps = [f for f in all_fps if f["n"] in ("PMJDY","APY","PMJJBY","PMSBY")]

    # --- Business / Transactions ---
    ftd_cnt = jun_txn.get("ftd_count",0)
    ftd_gtv = jun_txn.get("ftd_gtv",0)
    mtd_cnt = jun_txn.get("mtd_count",0)
    mtd_gtv = jun_txn.get("mtd_gtv",0)
    lmtd_cnt= lmtd_data.get("count",0)
    lmtd_gtv= lmtd_data.get("gtv",0)
    mtd_matm= jun_txn.get("mtd_matm",0) if c["matm_status"] else c["matm_jun"]
    ftd_matm= jun_txn.get("ftd_matm",0)

    gtv_chg_pct = pct(mtd_gtv - lmtd_gtv, lmtd_gtv) if lmtd_gtv else 0
    cnt_chg_pct = pct(mtd_cnt - lmtd_cnt, lmtd_cnt) if lmtd_cnt else 0

    # daily GTV for chart (last 9 days)
    sorted_dates = sorted(daily_jun.keys())
    daily_labels = [fmt_date(xl_date(d), "%-d %b") if xl_date(d) else str(d) for d in sorted_dates]
    daily_gtvs   = [round(daily_jun[d]["gtv"]/1e5,2) for d in sorted_dates]  # in Lakhs

    # by_type for product table
    txn_by_type = jun_txn.get("by_type", {})
    DISPLAY_TYPES = [
        ("AEPS ONUS Withdrawal","AEPS W/D","pb2"),
        ("AEPS ONUS Deposit","AEPS Deposit","pg"),
        ("Money Transfer","Money Transfer","pb2"),
        ("ATM Onus Withdrawal","mATM W/D","pp"),
        ("ATM Offus Withdrawal","mATM OffUs","pp"),
        ("Deposit","Deposit","pa"),
        ("Withdrawal","Withdrawal","pa"),
        ("BHARAT BILL PAYMENTS","BBPS","pn"),
        ("IMPS Fund Transfer","IMPS","pn"),
        ("Loan Deposit","Loan Deposit","pg"),
    ]

    # --- Commission ---
    apr_total = apr_bc.get("total",0)
    may_total = may_bc.get("total",0)
    comm_change = may_total - apr_total
    comm_change_sign = "▲" if comm_change>=0 else "▼"
    comm_change_cls  = "trend-up" if comm_change>=0 else "trend-dn"

    apr_products = apr_bc.get("products",{})
    may_products = may_bc.get("products",{})
    all_prods = sorted(set(list(apr_products.keys()) + list(may_products.keys())),
                       key=lambda x: -(may_products.get(x,{}).get("commission",0)))
    top_may_prods = build_top_products(may_bc)

    # --- Avg Balance ---
    ab_msg = c["ab_message"] or "अभी उपलब्ध नहीं।"
    ab_comm_apr = apr_bc.get("products",{}).get("AVERAGE BALANCE MAINTENANCE",{}).get("commission",0)
    ab_comm_may = may_bc.get("products",{}).get("AVERAGE BALANCE MAINTENANCE",{}).get("commission",0)

    # --- JSON data for JS ---
    fp_json   = json.dumps(all_fps, ensure_ascii=False)
    daily_lab = json.dumps(daily_labels)
    daily_gtv = json.dumps(daily_gtvs)

    apr_comm_rows = []
    for prod in all_prods[:20]:
        ac = apr_products.get(prod,{}).get("commission",0)
        mc = may_products.get(prod,{}).get("commission",0)
        if ac==0 and mc==0: continue
        chg = mc - ac
        apr_comm_rows.append({"prod":prod[:40],"apr":ac,"may":mc,"chg":chg})
    apr_comm_json = json.dumps(apr_comm_rows)

    top_may_json = json.dumps(top_may_prods)

    # --- Voice note ---
    # Build JS-safe script (escape backticks/backslashes)
    voice_script_js = voice_script.replace("\\","\\\\").replace("`","\\`").replace("${","\\${")

    if voice_b64:
        # Pre-generated high-quality audio (gTTS)
        voice_section = f"""
<div class="voice-box">
  <div class="voice-hdr">
    <span>🎙️ प्रदर्शन आवाज़ नोट</span>
    <span class="voice-badge">AI Voice Note</span>
  </div>
  <div class="voice-body">
    <audio id="vaAudio" src="data:audio/mpeg;base64,{voice_b64}" preload="auto"></audio>
    <div class="voice-controls">
      <button class="vbtn-lg" onclick="vaPlay()">▶ Play</button>
      <button class="vbtn-lg" onclick="vaPause()">⏸ Pause</button>
      <button class="vbtn-lg" onclick="vaRestart()">⟳ Restart</button>
      <a class="vbtn-lg vbtn-dl" download="VoiceNote_{code}.mp3" href="data:audio/mpeg;base64,{voice_b64}">⬇ Download MP3</a>
    </div>
    <div id="vaBar" style="background:#E2E8F0;border-radius:4px;height:5px;margin-top:8px">
      <div id="vaFill" style="background:#2563EB;height:5px;border-radius:4px;width:0%"></div>
    </div>
    <div id="vaTime" style="font-size:10px;color:#64748B;margin-top:3px">0:00 / 0:00</div>
  </div>
</div>"""
    else:
        # Web Speech Synthesis fallback (works in any modern browser)
        voice_section = f"""
<div class="voice-box">
  <div class="voice-hdr">
    <span>🎙️ प्रदर्शन आवाज़ नोट</span>
    <span class="voice-badge">Browser Voice</span>
  </div>
  <div class="voice-body">
    <div class="voice-controls">
      <button class="vbtn-lg" onclick="vaPlay()">▶ Play</button>
      <button class="vbtn-lg" onclick="vaPause()">⏸ Pause</button>
      <button class="vbtn-lg" onclick="vaRestart()">⟳ Restart</button>
      <a class="vbtn-lg vbtn-dl" id="vaDlBtn" download="VoiceNote_{code}.txt">⬇ Download Script</a>
    </div>
    <div id="vaStatus" style="font-size:10px;color:#64748B;margin-top:6px">Hindi voice ready. Press ▶ Play.</div>
    <div style="margin-top:8px;background:#F8FAFF;border:1px solid #E2E8F0;border-radius:6px;padding:8px;font-size:10px;color:#374151;line-height:1.7;max-height:80px;overflow-y:auto" id="vaScriptBox">{voice_script.replace(chr(10),'<br>')}</div>
  </div>
</div>"""

    # --- SLABS pills HTML ---
    slab_pills_html = ""
    for n, t, inc in SLABS:
        lbl = f"Super Slab ₹{inc:,}" if n==5 else f"Slab-{n} ₹{inc:,}"
        if n < cur_slab:
            scls = "s-done"
        elif n == cur_slab:
            scls = "s-done"
        elif n == cur_slab + 1:
            scls = "s-next"
        else:
            scls = "s-todo"
        chk = " ✓" if n <= cur_slab else ""
        slab_pills_html += f'<div class="sp {scls}">{lbl}{chk}</div>\n'

    # --- GAP to next slab ---
    gap_html = ""
    if 0 < cur_slab < 5:
        next_slab = SLABS[cur_slab]  # index cur_slab = slab cur_slab+1
        ach_map = {"pmjdy":c["jun_pmjdy"],"pmjjby":c["jun_pmjjby"],
                   "pmsby":c["jun_pmsby"],"apy":c["jun_apy"]}
        pnames  = {"pmjdy":"PMJDY","pmjjby":"PMJJBY","pmsby":"PMSBY","apy":"APY"}
        for k,v in next_slab[1].items():
            gap = v - ach_map[k]
            ok  = ach_map[k] >= v
            cls = "gi-ok" if ok else "gi-no"
            txt = f"✓ {ach_map[k]}/{v}" if ok else f"{ach_map[k]}/{v} — need {gap} more"
            gap_html += f'<div class="gap-item {cls}"><b>{pnames[k]}</b><br>{txt}</div>\n'
    elif cur_slab == 0:
        gap_html = '<div style="color:#EF4444;font-size:11px">Need any 3 of PMJDY/PMJJBY/PMSBY/APY to meet Slab-1 thresholds.</div>'

    # --- Focus product table rows (all_fps with voice buttons) ---
    fp_rows = ""
    for fp in all_fps:
        p   = pct(fp["mtd"], fp["tgt"]) if fp["tgt"] else 0
        cl  = color_pct(p)
        bc, btext = status_badge(p)
        tgt_disp = f'{fp["tgt"]}{fp.get("mark","")}'
        h_esc = fp["hindi"].replace("'", "\'")
        u_esc = fp["unit"].replace("'", "\'")
        fp_rows += f"""
<tr>
  <td><b>{fp["n"]}</b> <button class='vbtn-sm' onclick='speakProd("{h_esc}",{fp["mtd"]},{fp["tgt"]},"{u_esc}")' title='बोलें'>🔊</button></td>
  <td>{tgt_disp}</td>
  <td>{fp["ftd"]}</td>
  <td><b>{fp["mtd"]}</b>
    <div class="pb"><div class="pf" style="width:{min(p,100)}%;background:{cl}"></div></div>
  </td>
  <td><b>{p}%</b></td>
  <td><span class="pl {bc}">{btext}</span></td>
</tr>"""

    # --- Monthly comparison table ---
    mom_rows = ""
    for fp in all_fps:
        chg = fp["mtd"] - fp["may"]
        csgn = "▲" if chg >= 0 else "▼"
        ccls = "trend-up" if chg >= 0 else "trend-dn"
        mom_rows += f"""
<tr>
  <td>{fp["n"]}</td>
  <td>{fp["apr"]}</td>
  <td>{fp["may"]}</td>
  <td>{fp["mtd"]}</td>
  <td class="{ccls}">{csgn}{abs(chg)}</td>
</tr>"""

    # --- Txn by type rows — all types CSP actually transacted in ---
    txn_rows = ""
    BADGE_COLORS = ["pb2","pg","pp","pa","pn","pb","pv"]
    TXN_DISPLAY = {
        "STDR OPEN": "FD (STDR)", "STDR open": "FD (STDR)", "STDR": "FD (STDR)",
        "RD Account": "RD Account Opening", "RD OPEN": "RD Account Opening", "RD open": "RD Account Opening",
        "AEPS ONUS Withdrawal": "AEPS W/D (ONUS)", "AEPS OFFUS Withdrawal": "AEPS W/D (OFFUS)",
        "AEPS ONUS Deposit": "AEPS Deposit", "AEPS ONUS Fund Transfer": "AEPS Fund Transfer",
        "ATM Onus Withdrawal": "ATM W/D (ONUS)", "ATM Offus Withdrawal": "ATM W/D (OFFUS)",
        "Money Transfer": "Money Transfer", "Initial deposit": "Initial Deposit",
    }
    sorted_types = sorted(txn_by_type.items(), key=lambda x: -x[1]["count"])
    for i, (raw, d) in enumerate(sorted_types):
        if d["count"] == 0: continue
        cls = BADGE_COLORS[i % len(BADGE_COLORS)]
        label = TXN_DISPLAY.get(raw, raw)
        txn_rows += f"""
<tr>
  <td><span class="pl {cls}">{label}</span></td>
  <td>{d['count']}</td>
  <td>{fmt_inr(d['gtv'])}</td>
</tr>"""

    # --- Commission table rows ---
    comm_rows_html = ""
    for idx, row in enumerate(apr_comm_rows[:15]):
        cl = "#D1FAE5" if row["chg"]>0 else ("#FEE2E2" if row["chg"]<0 else "#fff")
        sign = "▲" if row["chg"]>0 else ("▼" if row["chg"]<0 else "—")
        scls = "trend-up" if row["chg"]>0 else ("trend-dn" if row["chg"]<0 else "")
        comm_rows_html += f"""
<tr style="background:{cl}">
  <td>{idx+1}</td>
  <td>{row['prod']}</td>
  <td>₹{row['apr']:,.0f}</td>
  <td>₹{row['may']:,.0f}</td>
  <td class="{scls}">{sign} ₹{abs(row['chg']):,.0f}</td>
</tr>"""

    # --- Passbook section (only if printer = Yes) ---
    pb_section = ""
    if c["pb_printer"]:
        pb_pct = pct(c["pb_jun"], c["tgt_pb"]) if c["tgt_pb"] else 0
        pb_cl  = color_pct(pb_pct)
        pb_section = f"""
<div class="sttl">Passbook Printing Achievement — {CURR_FULL}</div>
<div class="card">
  <div class="ct">Passbook Printing (Printer Available)</div>
  <div class="kg" style="margin-bottom:0">
    <div class="kc" style="border-top:2.5px solid #3B82F6">
      <div class="kl">{CURR_FULL} Target</div><div class="kv">{c['tgt_pb']}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid {pb_cl}">
      <div class="kl">MTD Achievement</div><div class="kv">{c['pb_jun']}</div>
      <div class="ks">{pb_pct}% of target</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #8B5CF6">
      <div class="kl">May Actual</div><div class="kv">{c['pb_may']}</div>
    </div>
  </div>
  <div class="pb" style="margin-top:10px;height:8px;border-radius:4px">
    <div class="pf" style="width:{min(pb_pct,100)}%;height:8px;border-radius:4px;background:{pb_cl}"></div>
  </div>
</div>"""

    # --- mATM section (only if mATM = Yes) ---
    matm_section = ""
    if c["matm_status"]:
        matm_pct = pct(c["matm_jun"], c["tgt_matm"]) if c["tgt_matm"] else 0
        matm_cl  = color_pct(matm_pct)
        matm_section = f"""
<div class="sttl">mATM Transaction Performance — {CURR_FULL}</div>
<div class="card">
  <div class="ct">mATM Transactions (Device Available)</div>
  <div class="kg" style="margin-bottom:0">
    <div class="kc" style="border-top:2.5px solid #3B82F6">
      <div class="kl">FTD ({ftd_disp})</div><div class="kv">{ftd_matm}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #10B981">
      <div class="kl">MTD ({CURR_FULL})</div><div class="kv">{c['matm_jun']}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #8B5CF6">
      <div class="kl">May Actual</div><div class="kv">{c['matm_may']}</div>
    </div>
  </div>
</div>"""

    # --- RD/FD section ---
    rd = may_bc.get("products",{}).get("RD OPEN",{}).get("txns",0) or \
         apr_bc.get("products",{}).get("RD OPEN",{}).get("txns",0)
    fd = may_bc.get("products",{}).get("STDR OPEN",{}).get("txns",0) or \
         apr_bc.get("products",{}).get("STDR OPEN",{}).get("txns",0)

    html = f"""<!DOCTYPE html>
<html lang="hi">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>CSP Dashboard — {name}</title>
<meta property="og:title" content="CSP Dashboard — {name}">
<meta property="og:description" content="Code: {code} | District: {district} | RM: {rm} | Tap to view your daily performance">
<meta property="og:type" content="website">
<meta property="og:site_name" content="{NETWORK_NAME} — Circle {CIRCLE_CODE}">
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:'Segoe UI',system-ui,sans-serif;background:#F2F6FF;color:#1E293B;font-size:13px}}
.hdr{{background:#1B3A6B;color:#fff;padding:11px 20px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:5px}}
.hdr h1{{font-size:15px;font-weight:500}}
.hdr-s{{font-size:10px;color:#90B4E0;margin-top:2px}}
.cbar{{background:#162F5A;color:#B8D0F0;padding:6px 20px;display:flex;gap:14px;font-size:11px;flex-wrap:wrap}}
.cbar b{{color:#E2EDFB}}
.dbar{{background:#EBF2FF;border-bottom:1px solid #BFDBFE;padding:5px 20px;display:flex;gap:12px;font-size:10px;color:#374151;flex-wrap:wrap;align-items:center}}
.dtag{{background:#DBEAFE;color:#1D4ED8;padding:1px 7px;border-radius:8px;font-weight:600;font-size:10px}}
.tabs{{display:flex;background:#fff;border-bottom:2px solid #E2E8F0;padding:0 16px;overflow-x:auto}}
.tab{{padding:10px 15px;font-size:12px;font-weight:500;color:#64748B;cursor:pointer;border-bottom:2.5px solid transparent;white-space:nowrap;margin-bottom:-2px}}
.tab.on{{color:#1D4ED8;border-bottom-color:#1D4ED8}}
.sec{{padding:12px 16px;display:none}}
.sec.on{{display:block}}
.sttl{{font-size:11px;font-weight:600;color:#1B3A6B;margin:12px 0 8px;letter-spacing:.5px;display:flex;align-items:center;gap:5px}}
.sttl::before{{content:'';width:3px;height:13px;background:#2563EB;border-radius:2px;flex-shrink:0}}
.kg{{display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:8px;margin-bottom:12px}}
.kc{{background:#fff;border:1px solid #E2E8F0;border-radius:8px;padding:11px;position:relative;overflow:hidden}}
.kl{{font-size:10px;color:#64748B;font-weight:500;margin-bottom:2px}}
.kv{{font-size:19px;font-weight:700;line-height:1.15}}
.ks{{font-size:10px;color:#94A3B8;margin-top:2px}}
.kb{{position:absolute;top:8px;right:8px;font-size:9px;padding:2px 6px;border-radius:7px;font-weight:600}}
.bup{{background:#D1FAE5;color:#065F46}}.bdn{{background:#FEE2E2;color:#991B1B}}.bok{{background:#DBEAFE;color:#1E40AF}}
.card{{background:#fff;border:1px solid #E2E8F0;border-radius:8px;padding:12px;margin-bottom:10px}}
.ct{{font-size:11px;font-weight:600;color:#1B3A6B;margin-bottom:8px;display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:5px}}
.g2{{display:grid;grid-template-columns:1fr 1fr;gap:10px}}
@media(max-width:600px){{.g2{{grid-template-columns:1fr}}}}
table{{width:100%;border-collapse:collapse;font-size:11px}}
th{{background:#F1F5F9;color:#374151;padding:6px 8px;text-align:left;font-weight:600;font-size:10px;border-bottom:1px solid #E2E8F0}}
td{{padding:5px 8px;border-bottom:1px solid #F8FAFF;color:#374151}}
tr:last-child td{{border-bottom:none}}
.pb{{background:#E2E8F0;border-radius:3px;height:5px;margin-top:3px}}
.pf{{height:5px;border-radius:3px}}
.pl{{display:inline-flex;font-size:9px;font-weight:600;padding:1px 6px;border-radius:8px}}
.pb2{{background:#DBEAFE;color:#1E40AF}}.pg{{background:#D1FAE5;color:#065F46}}
.pa{{background:#FEF3C7;color:#92400E}}.pr{{background:#FEE2E2;color:#991B1B}}
.pn{{background:#F1F5F9;color:#475569}}.pp{{background:#EDE9FE;color:#4C1D95}}
.dfs-box{{background:#F0FDF4;border:1px solid #A7F3D0;border-radius:8px;padding:11px;margin-bottom:10px}}
.dfs-slabs{{display:flex;gap:6px;flex-wrap:wrap;margin:8px 0}}
.sp{{padding:4px 10px;border-radius:12px;font-size:10px;font-weight:600;border:1.5px solid}}
.s-done{{background:#D1FAE5;border-color:#6EE7B7;color:#065F46}}
.s-next{{background:#FEF3C7;border-color:#FCD34D;color:#92400E}}
.s-todo{{background:#F1F5F9;border-color:#CBD5E1;color:#64748B}}
.gap-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(130px,1fr));gap:6px;margin-top:8px}}
.gap-item{{border-radius:6px;padding:6px 9px;font-size:10px;border:1px solid}}
.gi-ok{{background:#D1FAE5;border-color:#6EE7B7;color:#065F46}}
.gi-no{{background:#FEF3C7;border-color:#FDE68A;color:#92400E}}
.ab-msg{{background:#fff;border:1px solid #BFDBFE;border-radius:6px;padding:10px;font-size:11px;line-height:1.75;color:#1E293B;margin-bottom:8px;white-space:pre-line}}
.trend-up{{color:#065F46;font-weight:700}}.trend-dn{{color:#991B1B;font-weight:700}}
.profile-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:8px;margin-bottom:12px}}
.prow{{background:#fff;border:1px solid #E2E8F0;border-radius:7px;padding:8px 11px}}
.plbl{{font-size:9px;color:#94A3B8;font-weight:500;text-transform:uppercase;letter-spacing:.5px}}
.pval{{font-size:12px;font-weight:600;color:#1E293B;margin-top:1px}}
.infra-row{{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:12px}}
.infra-tag{{padding:5px 12px;border-radius:20px;font-size:10px;font-weight:600;border:1px solid}}
.it-y{{background:#D1FAE5;border-color:#6EE7B7;color:#065F46}}
.it-n{{background:#FEE2E2;border-color:#FCA5A5;color:#991B1B}}
/* Voice Note */
.voice-box{{background:#fff;border:1px solid #BFDBFE;border-radius:8px;padding:12px;margin:8px 16px;box-shadow:0 1px 6px rgba(37,99,235,0.08)}}
.voice-hdr{{display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;font-size:12px;font-weight:600;color:#1B3A6B}}
.voice-badge{{background:#EFF6FF;border:1px solid #BFDBFE;color:#1D4ED8;padding:2px 8px;border-radius:10px;font-size:9px;font-weight:600}}
.voice-body{{}}
.voice-controls{{display:flex;gap:6px;flex-wrap:wrap}}
.vbtn-lg{{background:#EFF6FF;border:1px solid #BFDBFE;color:#1D4ED8;padding:5px 12px;border-radius:6px;cursor:pointer;font-size:11px;font-weight:600;text-decoration:none;display:inline-block}}
.vbtn-lg:hover{{background:#DBEAFE}}
.vbtn-dl{{background:#F0FDF4;border-color:#A7F3D0;color:#065F46}}
.stamp{{background:#EBF2FF;padding:3px 20px;font-size:9px;color:#64748B;text-align:right}}
.earningbar{{background:#112E58;color:#B8D0F0;padding:5px 20px;display:flex;gap:20px;font-size:11px;flex-wrap:wrap;align-items:center}}
.earn-val{{color:#FBBF24;font-size:13px}}
.target-val{{color:#34D399}}
.vbtn-sm{{background:none;border:none;cursor:pointer;font-size:11px;padding:0 2px;opacity:0.8}}
.target-val{{color:#34D399}}
.vbtn-sm{{background:transparent;border:none;cursor:pointer;font-size:12px;padding:0 3px;vertical-align:middle;line-height:1}}
.vbtn-sm:hover{{opacity:0.7}}
</style>
</head>
<body>

<div class="hdr">
  <div>
    <h1>CSP Performance &amp; Business Dashboard</h1>
    <div class="hdr-s">Circle {CIRCLE_CODE} &nbsp;|&nbsp; {COMPANY_NAME} &nbsp;|&nbsp; {NETWORK_NAME}</div>
  </div>
  <div style="text-align:right;font-size:11px;color:#90B4E0">
    Today: <b style="color:#fff">{gen_date}</b><br>
    FTD: {ftd_disp} &nbsp;|&nbsp; MTD: {mtd_disp}
  </div>
</div>

<div class="cbar">
  <span><b>{name}</b></span>
  <span>Code: <b>{code}</b></span>
  <span>Category: <b>{category}</b></span>
  <span>District: <b>{district}, {state}</b></span>
  <span>RM: <b>{rm}</b></span>
  <span>Branch: <b>{branch_code} — {branch_name}</b></span>
  <span style="color:#6EE7B7">&#11044; {term_status or 'Active'}</span>
</div>

<div class="dbar">
  <span><span class="dtag">FTD</span>&nbsp;{ftd_disp}</span>
  <span><span class="dtag">MTD</span>&nbsp;{mtd_disp}</span>
  <span><span class="dtag">LMTD</span>&nbsp;{lmtd_disp}</span>
  <span style="color:#94A3B8">&#9432; Settled data only</span>
</div>

<div class="earningbar">
  <span>{PREV_SHORT} Earning: <b class="earn-val">&#8377;{c['comm_may']:,.0f}</b></span>
  <span style="color:#4B6A9A">|</span>
  <span>{CURR_SHORT} Commission Target: <b class="earn-val target-val">&#8377;{c['comm_jun_tgt']:,.0f}</b></span>
</div>

<div class="tabs">
  <div class="tab on" onclick="sw('s1',this)">&#9685; Focus Products &amp; Profile</div>
  <div class="tab" onclick="sw('s2',this)">&#9685; Business &amp; Transactions</div>
  <div class="tab" onclick="sw('s3',this)">&#9685; Average Balance</div>
  <div class="tab" onclick="sw('s4',this)">&#9685; Product-wise Commission</div>
</div>

<!-- ===== SECTION 1 ===== -->
<div id="s1" class="sec on">

  <div class="sttl">DFS Incentive Slab Status — {CURR_FULL}</div>
  <div class="dfs-box">
    <div class="ct">DFS Incentive Slab
      <span style="font-size:10px;color:#374151;font-weight:400">Rule: Any 3 of 4 products (PMJDY / PMJJBY / PMSBY / APY)</span>
    </div>
    <div class="dfs-slabs">
      {slab_pills_html}
    </div>
    <div style="font-size:11px;color:#374151;margin:4px 0">
      <b style="color:{'#065F46' if cur_slab>0 else '#EF4444'}">
        {'Currently ' + dfs_label if cur_slab > 0 else 'Not yet qualified — ' + dfs_label}
      </b>
    </div>
    <div class="gap-grid">{gap_html}</div>
    <div style="margin-top:10px;overflow-x:auto">
      <table style="font-size:10px;min-width:400px">
        <thead><tr style="background:#E8F5E9">
          <th>Product</th><th>Slab-1</th><th>Slab-2</th><th>Slab-3</th><th>Slab-4</th><th>Super</th><th>Jun MTD</th>
        </tr></thead>
        <tbody>
          <tr><td>PMJDY</td><td>8</td><td>10</td><td>12</td><td>14</td><td>30</td><td><b>{c['jun_pmjdy']}</b></td></tr>
          <tr><td>PMJJBY</td><td>12</td><td>14</td><td>16</td><td>18</td><td>50</td><td><b>{c['jun_pmjjby']}</b></td></tr>
          <tr><td>PMSBY</td><td>20</td><td>25</td><td>30</td><td>35</td><td>100</td><td><b>{c['jun_pmsby']}</b></td></tr>
          <tr><td>APY</td><td>3</td><td>4</td><td>5</td><td>6</td><td>15</td><td><b>{c['jun_apy']}</b></td></tr>
        </tbody>
      </table>
    </div>
  </div>

  <div class="sttl">Focus Products Achievement — {CURR_FULL}</div>
  <div class="g2">
    <div class="card">
      <div class="ct">Target vs Achievement (FTD &amp; MTD)</div>
      <table>
        <thead><tr><th>Product</th><th>Target</th><th>FTD</th><th>MTD</th><th>%</th><th>Status</th></tr></thead>
        <tbody>{fp_rows}</tbody>
      </table>
    </div>
    <div class="card">
      <div class="ct">Achievement Chart — {CURR_FULL}</div>
      <div style="position:relative;height:240px">
        <canvas id="fpChart"></canvas>
      </div>
    </div>
  </div>

  <div class="sttl">Monthly Comparison — {LMTD_FULL}, {PREV_FULL}, {CURR_FULL}</div>
  <div class="g2">
    <div class="card">
      <div class="ct">Month-over-Month Achievement</div>
      <table>
        <thead><tr><th>Product</th><th>{LMTD_SHORT}</th><th>{PREV_SHORT}</th><th>{CURR_SHORT} MTD</th><th>Trend</th></tr></thead>
        <tbody>{mom_rows}</tbody>
      </table>
    </div>
    <div class="card">
      <div class="ct">Focus Products — Monthly Comparison Chart ({LMTD_SHORT} / {PREV_SHORT} / {CURR_SHORT})</div>
      <div style="position:relative;height:250px">
        <canvas id="momChart"></canvas>
      </div>
    </div>
  </div>

  <div class="sttl">Weekly Focus Product Achievement — {CURR_FULL}</div>
  <div class="card">
    <div class="ct">MTD Progress (Weekly breakdown from transaction data where available)</div>
    <div style="overflow-x:auto">
      <table>
        <thead><tr><th>Product</th><th>W1 (1–7)</th><th>W2 (8+)</th><th>MTD Total</th><th>Target</th><th>% Done</th></tr></thead>
        <tbody id="wkTbl"></tbody>
      </table>
    </div>
    <div style="position:relative;height:180px;margin-top:12px">
      <canvas id="wkChart"></canvas>
    </div>
  </div>

</div>

<!-- ===== SECTION 2 ===== -->
<div id="s2" class="sec">
  <div class="sttl">Gross Transaction Value (GTV)</div>
  <div class="kg">
    <div class="kc" style="border-top:2.5px solid #3B82F6">
      <div class="kl">FTD GTV ({ftd_disp})</div>
      <div class="kv">{fmt_inr(ftd_gtv)}</div>
      <div class="ks">{ftd_cnt} transactions</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #10B981">
      <div class="kl">MTD GTV ({mtd_disp})</div>
      <div class="kv">{fmt_inr(mtd_gtv)}</div>
      <div class="ks">{mtd_cnt} transactions</div>
      <span class="kb {'bup' if gtv_chg_pct>=0 else 'bdn'}">{'▲' if gtv_chg_pct>=0 else '▼'}{abs(gtv_chg_pct)}%</span>
    </div>
    <div class="kc" style="border-top:2.5px solid #8B5CF6">
      <div class="kl">LMTD GTV ({lmtd_disp})</div>
      <div class="kv">{fmt_inr(lmtd_gtv)}</div>
      <div class="ks">{lmtd_cnt} transactions</div>
    </div>
  </div>
  <div class="kg">
    <div class="kc" style="border-top:2.5px solid #F59E0B">
      <div class="kl">FTD Count</div>
      <div class="kv">{ftd_cnt}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #10B981">
      <div class="kl">MTD Count</div>
      <div class="kv">{mtd_cnt}</div>
      <span class="kb {'bup' if cnt_chg_pct>=0 else 'bdn'}">{'▲' if cnt_chg_pct>=0 else '▼'}{abs(cnt_chg_pct)}%</span>
    </div>
    <div class="kc" style="border-top:2.5px solid #8B5CF6">
      <div class="kl">LMTD Count</div>
      <div class="kv">{lmtd_cnt}</div>
    </div>
  </div>
  <div class="g2">
    <div class="card">
      <div class="ct">Product-wise Transaction Count (MTD)</div>
      <table>
        <thead><tr><th>Product</th><th>MTD Count</th><th>MTD GTV</th></tr></thead>
        <tbody>{txn_rows}</tbody>
        <tfoot>
          <tr style="background:#F8FAFF;font-weight:600">
            <td>TOTAL</td><td>{mtd_cnt}</td><td>{fmt_inr(mtd_gtv)}</td>
          </tr>
        </tfoot>
      </table>
    </div>
    <div class="card">
      <div class="ct">Daily GTV Trend — {CURR_FULL} (Lakhs ₹)</div>
      <div style="position:relative;height:200px">
        <canvas id="gtvChart"></canvas>
      </div>
    </div>
  </div>
</div>

<!-- ===== SECTION 3 ===== -->
<div id="s3" class="sec">
  <div class="sttl">Average Balance Performance</div>
  <div class="kg">
    <div class="kc" style="border-top:2.5px solid #0EA5E9">
      <div class="kl">Total BSBD Accounts</div>
      <div class="kv">{c['total_accts']:,}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #10B981">
      <div class="kl">Average Balance / Account</div>
      <div class="kv">{fmt_inr(c['avg_bal'])}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #F59E0B">
      <div class="kl">{PREV_SHORT} Avg Bal Commission</div>
      <div class="kv">{fmt_inr(ab_comm_may)}</div>
    </div>
  </div>
  <div class="card">
    <div class="ct">Average Balance Message (Hindi)</div>
    <div class="ab-msg">{ab_msg}</div>
    <div style="background:#F0FDF4;border:1px solid #A7F3D0;border-radius:6px;padding:10px;font-size:10px">
      <b style="color:#065F46">SBI Avg Balance Commission Slabs (Min. 200 BSBD accounts):</b>
      <table style="margin-top:8px;font-size:10px;border-collapse:collapse;width:100%">
        <thead><tr style="background:#D1FAE5">
          <th style="padding:5px 8px;text-align:left">Weekly Avg Balance / Account</th>
          <th style="padding:5px 8px;text-align:center">Incentive Rate (p.a.)</th>
          <th style="padding:5px 8px;text-align:center">Max Payable</th>
        </tr></thead>
        <tbody>
          <tr><td style="padding:4px 8px">Up to ₹2,500</td><td style="text-align:center;color:#EF4444;font-weight:600">NIL</td><td style="text-align:center;color:#64748B">NA</td></tr>
          <tr style="background:#F0FDF4"><td style="padding:4px 8px">₹2,501 – ₹4,000</td><td style="text-align:center;color:#F59E0B;font-weight:600">1.10%</td><td style="text-align:center;font-weight:600">₹25,000</td></tr>
          <tr><td style="padding:4px 8px">₹4,001 – ₹6,000</td><td style="text-align:center;color:#10B981;font-weight:600">1.20%</td><td style="text-align:center;font-weight:600">₹35,000</td></tr>
          <tr style="background:#F0FDF4"><td style="padding:4px 8px">₹6,001 – ₹10,000</td><td style="text-align:center;color:#3B82F6;font-weight:600">1.25%</td><td style="text-align:center;font-weight:600">₹40,000</td></tr>
          <tr><td style="padding:4px 8px">Above ₹10,000</td><td style="text-align:center;color:#8B5CF6;font-weight:600">1.30%</td><td style="text-align:center;font-weight:600">₹50,000</td></tr>
        </tbody>
      </table>
    </div>
  </div>
</div>

<!-- ===== SECTION 4 ===== -->
<div id="s4" class="sec">
  <div class="sttl">Product-wise Commission — {LMTD_SHORT} vs {PREV_SHORT}</div>
  <div class="kg">
    <div class="kc" style="border-top:2.5px solid #3B82F6">
      <div class="kl">{LMTD_SHORT} Total Commission</div>
      <div class="kv">₹{apr_total:,.0f}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #10B981">
      <div class="kl">{PREV_SHORT} Total Commission</div>
      <div class="kv">₹{may_total:,.0f}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid {'#10B981' if comm_change>=0 else '#EF4444'}">
      <div class="kl">Net Change ({LMTD_SHORT}→{PREV_SHORT})</div>
      <div class="kv {comm_change_cls}">{comm_change_sign} ₹{abs(comm_change):,.0f}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #F59E0B">
      <div class="kl">{CURR_SHORT} Target</div>
      <div class="kv">₹{c['comm_jun_tgt']:,.0f}</div>
    </div>
  </div>
  <div class="g2">
    <div class="card">
      <div class="ct">Commission Breakdown — {PREV_SHORT}</div>
      <div style="position:relative;height:250px">
        <canvas id="commPie"></canvas>
      </div>
    </div>
    <div class="card">
      <div class="ct">Top Products Comparison ({LMTD_SHORT} vs {PREV_SHORT})</div>
      <div style="position:relative;height:250px">
        <canvas id="commBar"></canvas>
      </div>
    </div>
  </div>
  <div style="display:flex;gap:8px;flex-wrap:wrap;font-size:10px;margin-bottom:8px">
    <span><span style="display:inline-block;width:10px;height:10px;background:#D1FAE5;border-radius:2px"></span> Higher in May</span>
    <span><span style="display:inline-block;width:10px;height:10px;background:#FEE2E2;border-radius:2px"></span> Lower in May</span>
  </div>
  <div style="overflow-x:auto">
    <table style="min-width:500px">
      <thead><tr>
        <th>#</th><th>Product / Transaction Type</th>
        <th>{LMTD_SHORT} (₹)</th><th>{PREV_SHORT} (₹)</th><th>Change</th>
      </tr></thead>
      <tbody>{comm_rows_html}</tbody>
    </table>
  </div>
</div>

<div class="stamp">Dashboard generated: {gen_date} &nbsp;|&nbsp; Data sources: Calling Sheet, {FILE_TXN_CURR}, BC Reports ({LMTD_SHORT} &amp; {PREV_SHORT}) &nbsp;|&nbsp; CSP {csp_num} of {total_csps}</div>

<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.js"></script>
<script>
// ── Tab switching ──
function sw(id, el) {{
  document.querySelectorAll('.sec').forEach(s=>s.classList.remove('on'));
  document.querySelectorAll('.tab').forEach(t=>t.classList.remove('on'));
  document.getElementById(id).classList.add('on');
  el.classList.add('on');
}}

// ── Voice audio ──
const VOICE_SCRIPT = `{voice_script_js}`;
const vaAudio = document.getElementById('vaAudio');
const vaFill  = document.getElementById('vaFill');
const vaTime  = document.getElementById('vaTime');
const vaStatus= document.getElementById('vaStatus');
const vaDlBtn = document.getElementById('vaDlBtn');

// Download script as .txt
if(vaDlBtn){{
  const blob = new Blob([VOICE_SCRIPT], {{type:'text/plain;charset=utf-8'}});
  vaDlBtn.href = URL.createObjectURL(blob);
}}

function fmtTime(s){{let m=Math.floor(s/60),ss=Math.floor(s%60);return m+':'+(ss<10?'0':'')+ss;}}
if(vaAudio){{
  // Pre-generated audio mode
  vaAudio.addEventListener('timeupdate',()=>{{
    const p = vaAudio.currentTime/vaAudio.duration*100;
    if(vaFill) vaFill.style.width=p+'%';
    if(vaTime) vaTime.textContent=fmtTime(vaAudio.currentTime)+' / '+fmtTime(vaAudio.duration||0);
  }});
  function vaPlay(){{vaAudio.play();}}
  function vaPause(){{vaAudio.pause();}}
  function vaRestart(){{vaAudio.currentTime=0;vaAudio.play();}}
}} else {{
  // Web Speech Synthesis fallback
  const synth = window.speechSynthesis;
  let utter = null;
  function setupUtter(){{
    utter = new SpeechSynthesisUtterance(VOICE_SCRIPT);
    utter.lang = 'hi-IN';
    utter.rate = 0.88;
    utter.pitch = 1.1;
    const voices = synth.getVoices();
    const hv = voices.find(v=>/swara/i.test(v.name))
            || voices.find(v=>/kalpana/i.test(v.name))
            || voices.find(v=>/lekha/i.test(v.name))
            || voices.find(v=>v.lang==='hi-IN')
            || voices.find(v=>v.lang.startsWith('hi'));
    if(hv) utter.voice=hv;
    utter.onstart = ()=>{{ if(vaStatus) vaStatus.textContent='🔊 Playing...'; }};
    utter.onend   = ()=>{{ if(vaStatus) vaStatus.textContent='✓ Finished. Press ▶ to replay.'; }};
    utter.onerror = (e)=>{{ if(vaStatus) vaStatus.textContent='⚠ Voice error: '+e.error+'. Ensure Hindi TTS is installed.'; }};
  }}
  function vaPlay(){{
    if(synth.paused){{ synth.resume(); return; }}
    synth.cancel(); setupUtter(); synth.speak(utter);
  }}
  function vaPause(){{ synth.pause(); if(vaStatus) vaStatus.textContent='⏸ Paused'; }}
  function vaRestart(){{ synth.cancel(); setupUtter(); synth.speak(utter); }}
  // Auto-load voices
  if(synth.onvoiceschanged !== undefined) synth.onvoiceschanged = setupUtter;
  setupUtter();
}}

// ── Security: token check ──
(function(){{
  const EXPECTED = "{token}";
  const params = new URLSearchParams(window.location.search);
  const t = params.get('t');
  if(EXPECTED && (!t || t !== EXPECTED)){{
    document.body.innerHTML = '<div style="display:flex;align-items:center;justify-content:center;height:80vh;flex-direction:column;font-family:sans-serif"><div style="font-size:48px">🚫</div><h2 style="color:#EF4444;margin:10px 0">Access Denied</h2><p style="color:#64748B">This dashboard link is not valid for your account.</p></div>';
    return;
  }}
}})();

// ── Indian voice functions ──
function getIndianVoice(){{
  const voices = window.speechSynthesis.getVoices();
  return voices.find(v=>/swara/i.test(v.name))
      || voices.find(v=>/kalpana/i.test(v.name))
      || voices.find(v=>/lekha/i.test(v.name))
      || voices.find(v=>v.lang==='hi-IN')
      || voices.find(v=>v.lang.startsWith('hi'))
      || null;
}}
function speakProd(hindiName, mtd, tgt, unit){{
  const gap = tgt>mtd
    ? `लक्ष्य पूर्ण करने के लिए ${{tgt-mtd}} और ${{unit}} बाकी हैं।`
    : 'लक्ष्य पूर्ण हो गया है। बधाई!';
  const text = `${{hindiName}} — इस महीने ${{mtd}} ${{unit}}। लक्ष्य ${{tgt}}। ${{gap}}`;
  const u = new SpeechSynthesisUtterance(text);
  u.lang='hi-IN'; u.rate=0.85; u.pitch=1.05;
  const v=getIndianVoice(); if(v) u.voice=v;
  window.speechSynthesis.cancel();
  window.speechSynthesis.speak(u);
}}

// ── Chart.js defaults ──
Chart.defaults.font.size=9;
Chart.defaults.plugins.legend.labels.boxWidth=9;

// ── Focus Products Chart ──
const FP_DATA = {fp_json};
const fpChart=new Chart(document.getElementById('fpChart'),{{
  type:'bar',
  data:{{
    labels: FP_DATA.map(f=>f.n),
    datasets:[
      {{label:'Target',data:FP_DATA.map(f=>f.tgt),backgroundColor:'rgba(226,232,240,0.85)',borderWidth:0}},
      {{label:'MTD',data:FP_DATA.map(f=>f.mtd),backgroundColor:FP_DATA.map(f=>f.mtd/Math.max(f.tgt,1)>=1?'#10B981':f.mtd/Math.max(f.tgt,1)>=0.6?'#F59E0B':'#EF4444'),borderWidth:0,borderRadius:3}},
      {{label:'FTD',data:FP_DATA.map(f=>f.ftd),backgroundColor:'rgba(37,99,235,0.3)',borderWidth:0,borderRadius:2}},
    ]
  }},
  options:{{responsive:true,maintainAspectRatio:false,
    plugins:{{legend:{{display:true,position:'top'}}}},
    scales:{{x:{{ticks:{{maxRotation:30}}}},y:{{ticks:{{stepSize:5}}}}}}
  }}
}});

// ── Monthly Comparison Chart ──
new Chart(document.getElementById('momChart'),{{
  type:'bar',
  data:{{
    labels: FP_DATA.map(f=>f.n),
    datasets:[
      {{label:'{LMTD_SHORT}',data:FP_DATA.map(f=>f.apr),backgroundColor:'rgba(226,232,240,0.9)',borderWidth:0,borderRadius:2}},
      {{label:'{PREV_SHORT}',data:FP_DATA.map(f=>f.may),backgroundColor:'rgba(96,165,250,0.7)',borderWidth:0,borderRadius:2}},
      {{label:'{CURR_SHORT} MTD',data:FP_DATA.map(f=>f.mtd),backgroundColor:'rgba(16,185,129,0.85)',borderWidth:0,borderRadius:2}},
    ]
  }},
  options:{{responsive:true,maintainAspectRatio:false,
    plugins:{{legend:{{display:true,position:'top'}}}},
    scales:{{x:{{ticks:{{maxRotation:20}}}},y:{{}}}}
  }}
}});

// ── Weekly Table ──
const wkTbl = document.getElementById('wkTbl');
const wkData = FP_DATA.map(f => {{
  // Approximate: w1 = ftd proportional, rest = remainder
  const mtd = f.mtd, ftd = f.ftd, tgt = f.tgt;
  const w1 = Math.max(0, mtd - ftd);  // rough: w1 = mtd - last_day
  const w2 = ftd;
  const p = tgt>0?Math.round(mtd/tgt*100):0;
  return {{n:f.n, w1, w2, mtd, tgt, p}};
}});
wkData.forEach(w => {{
  const cl = w.p>=100?'#10B981':w.p>=60?'#F59E0B':'#EF4444';
  wkTbl.innerHTML += `<tr>
    <td><b>${{w.n}}</b></td>
    <td>${{w.w1}}</td><td>${{w.w2}}</td>
    <td><b>${{w.mtd}}</b></td><td>${{w.tgt}}</td>
    <td><b style="color:${{cl}}">${{w.p}}%</b></td>
  </tr>`;
}});

// ── Weekly Chart ──
new Chart(document.getElementById('wkChart'),{{
  type:'bar',
  data:{{
    labels: wkData.map(w=>w.n),
    datasets:[
      {{label:'W1 (1–7)',data:wkData.map(w=>w.w1),backgroundColor:'rgba(96,165,250,0.7)',borderRadius:2}},
      {{label:'W2 (8+)',data:wkData.map(w=>w.w2),backgroundColor:'rgba(16,185,129,0.7)',borderRadius:2}},
    ]
  }},
  options:{{responsive:true,maintainAspectRatio:false,
    plugins:{{legend:{{position:'top'}}}},
    scales:{{x:{{}},y:{{stacked:false}}}}
  }}
}});

// ── GTV Trend Chart ──
const gtvChart=new Chart(document.getElementById('gtvChart'),{{
  type:'line',
  data:{{
    labels: {daily_lab},
    datasets:[{{
      label:'GTV (₹ Lakhs)',
      data:{daily_gtv},
      borderColor:'#2563EB',backgroundColor:'rgba(37,99,235,0.08)',
      fill:true,tension:0.3,pointRadius:3
    }}]
  }},
  options:{{responsive:true,maintainAspectRatio:false,
    plugins:{{legend:{{display:false}}}},
    scales:{{y:{{title:{{display:true,text:'₹ Lakhs'}}}}}}
  }}
}});

// ── Commission Charts ──
const TOP_MAY = {top_may_json};
if(TOP_MAY.length>0){{
  new Chart(document.getElementById('commPie'),{{
    type:'doughnut',
    data:{{
      labels: TOP_MAY.map(p=>p.name.substring(0,20)),
      datasets:[{{
        data: TOP_MAY.map(p=>p.commission),
        backgroundColor:['#3B82F6','#10B981','#F59E0B','#EF4444','#8B5CF6','#06B6D4'],
        borderWidth:1
      }}]
    }},
    options:{{responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{position:'right',labels:{{font:{{size:8}},boxWidth:8}}}}}}
    }}
  }});
}}

const APR_COMM = {apr_comm_json};
const TOP8 = APR_COMM.filter(r=>r.apr>0||r.may>0).slice(0,8);
if(TOP8.length>0){{
  new Chart(document.getElementById('commBar'),{{
    type:'bar',
    data:{{
      labels: TOP8.map(r=>r.prod.substring(0,18)),
      datasets:[
        {{label:"{LMTD_SHORT}",data:TOP8.map(r=>r.apr),backgroundColor:'rgba(226,232,240,0.9)',borderRadius:2}},
        {{label:"{PREV_SHORT}",data:TOP8.map(r=>r.may),backgroundColor:'rgba(37,99,235,0.7)',borderRadius:2}},
      ]
    }},
    options:{{
      indexAxis:'y',responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{position:'top'}}}},
      scales:{{x:{{title:{{display:true,text:'₹'}}}},y:{{ticks:{{font:{{size:8}}}}}}}}
    }}
  }});
}}
</script>
</body>
</html>"""
    return html

# ── 8. Main ──────────────────────────────────────────────────────────────
def main():
    print("=" * 60)
    print("  CSP Dashboard Generator")
    print("=" * 60)
    today = date.today()
    gen_date = fmt_date(today, "%-d %B %Y")

    print("\n[1/6] Loading Calling Sheet...")
    csps = load_calling_sheet()
    print(f"  {len(csps)} active CSPs loaded")

    print("\n[2/6] Loading Transaction data (June)...")
    jun_csp, max_d_jun, daily_jun = load_transactions(FILE_TXN_CURR)
    ftd_date = xl_date(max_d_jun)
    ftd_str  = fmt_date(ftd_date, "%-d %b") if ftd_date else "Latest"
    print(f"  FTD date: {ftd_str}  |  Unique CSPs: {len(jun_csp)}")

    print("\n[3/6] Loading LMTD from May transactions...")
    # LMTD window: 1st of May to same day-of-month as FTD date in June
    if ftd_date:
        may_min = (date(ftd_date.year, 5, 1) - EXCEL_EPOCH).days
        may_max = (date(ftd_date.year, 5, ftd_date.day) - EXCEL_EPOCH).days
    else:
        may_min = (date(2026, 5, 1) - EXCEL_EPOCH).days
        may_max = (date(2026, 5, 17) - EXCEL_EPOCH).days
    lmtd_csp = load_lmtd(FILE_TXN_PREV, may_min, may_max)
    if not lmtd_csp:
        # Fallback to calling sheet counts if file missing or failed
        lmtd_csp = {cx["code"]: {"count": cx["txn_may"], "gtv": 0.0, "matm": cx["matm_may"]}
                    for cx in csps}
        print(f"  LMTD fallback: count from calling sheet, GTV=0")
    else:
        total_lmtd_gtv = sum(d["gtv"] for d in lmtd_csp.values())
        print(f"  LMTD ready: {len(lmtd_csp)} CSPs | GTV={fmt_inr(total_lmtd_gtv)}")

    print("\n[4/6] Loading BC Reports (Apr & May)...")
    apr_bc_all = load_bc_report(FILE_BC_LMTD)
    may_bc_all = load_bc_report(FILE_BC_PREV)
    print(f"  Apr: {len(apr_bc_all)} CSPs  |  May: {len(may_bc_all)} CSPs")

    print("\n[5/6] Generating dashboards...")
    total = len(csps)
    errors = []

    # Helper: same target logic as generate_html()
    def _tv(t, lm):
        if t and t > 0: return int(t)
        return max(1, round(lm * 0.15)) if lm > 0 else 1

    # Collect exact per-CSP computed values for circle dashboard
    # Done for ALL CSPs (including skipped) so circle totals are always correct
    circle_rows = []

    for idx, c in enumerate(csps):
        code = c["code"]
        num  = idx + 1

        # Per-CSP data (needed for both collection and generation)
        jt   = jun_csp.get(code, {})
        lt   = lmtd_csp.get(code, {})
        abc  = apr_bc_all.get(code, {"total":0,"products":{}})
        mbc  = may_bc_all.get(code, {"total":0,"products":{}})

        # Compute exactly what generate_html() computes for focus products
        may_rd = int(round(mbc.get("products",{}).get("RD OPEN",  {}).get("txns",0)))
        may_fd = int(round(mbc.get("products",{}).get("STDR OPEN",{}).get("txns",0)))
        apr_rd = int(round(abc.get("products",{}).get("RD OPEN",  {}).get("txns",0)))
        apr_fd = int(round(abc.get("products",{}).get("STDR OPEN",{}).get("txns",0)))

        circle_rows.append({
            "code": code,
            # Targets (with fallback — same as _tgt() in generate_html)
            "t_pmjdy":  _tv(c["tgt_pmjdy"],  c["may_pmjdy"]),
            "t_apy":    _tv(c["tgt_apy"],    c["may_apy"]),
            "t_pmjjby": _tv(c["tgt_pmjjby"], c["may_pmjjby"]),
            "t_pmsby":  _tv(c["tgt_pmsby"],  c["may_pmsby"]),
            "t_rd":     _tv(0, may_rd),
            "t_fd":     _tv(0, may_fd),
            "t_pb":     _tv(c.get("tgt_pb",0), c.get("pb_may",0) or 0) if c["pb_printer"] else 0,
            "t_matm":   _tv(c.get("tgt_matm",0), lt.get("matm", c["matm_may"])) if c["matm_status"] else 0,
            # Jun MTD achievements
            "jun_pmjdy":  c["jun_pmjdy"],  "jun_apy":    c["jun_apy"],
            "jun_pmjjby": c["jun_pmjjby"], "jun_pmsby":  c["jun_pmsby"],
            "jun_rd":     sum(jt.get("by_type",{}).get(k,{}).get("count",0) for k in ("RD Account","RD OPEN","RD open","RD")),
            "jun_fd":     sum(jt.get("by_type",{}).get(k,{}).get("count",0) for k in ("STDR open","STDR OPEN","STDR")),
            "pb_jun":     c["pb_jun"]    if c["pb_printer"]  else 0,
            "matm_jun":   c["matm_jun"]  if c["matm_status"] else 0,
            # FTD
            "ftd_pmjdy":  c["ftd_pmjdy"], "ftd_apy":    c["ftd_apy"],
            "ftd_pmjjby": c["ftd_pmjjby"],"ftd_pmsby":  c["ftd_pmsby"],
            "ftd_pb":     c.get("ftd_pb",0) if c["pb_printer"] else 0,
            "ftd_matm":   jt.get("ftd_matm",0) if c["matm_status"] else 0,
            # May (last month)
            "may_pmjdy":  c["may_pmjdy"], "may_apy":    c["may_apy"],
            "may_pmjjby": c["may_pmjjby"],"may_pmsby":  c["may_pmsby"],
            "may_rd": may_rd, "may_fd": may_fd,
            "pb_may":     c["pb_may"]   if c["pb_printer"]  else 0,
            "matm_may":   c["matm_may"] if c["matm_status"] else 0,
            # Apr
            "apr_pmjdy":  c["apr_pmjdy"], "apr_apy":    c["apr_apy"],
            "apr_pmjjby": c["apr_pmjjby"],"apr_pmsby":  c["apr_pmsby"],
            "apr_rd": apr_rd, "apr_fd": apr_fd,
            # Flags
            "pb_printer":   c["pb_printer"],
            "matm_status":  c["matm_status"],
        })

        fname = csp_filename(code, c['name'])
        out_path_check = os.path.join(OUT_DIR, fname)
        if os.path.exists(out_path_check) and os.path.getsize(out_path_check) > 0:
            print(f"  [{num:3}/{total}] {code} — SKIP (already generated)")
            continue
        print(f"  [{num:3}/{total}] {code} — {c['name'][:30]}", end="", flush=True)

        # Voice note
        voice_b64 = None
        script = build_voice_script(c, jt, lt)
        voice_b64 = get_voice_audio(script, code)

        # Generate HTML
        try:
            tok = hashlib.md5((code + os.environ.get('CSP_TOKEN_SECRET','CHANGE_ME')).encode()).hexdigest()[:8]
            html = generate_html(
                c, gen_date, ftd_str, max_d_jun,
                jt, lt, daily_jun,
                abc, mbc, voice_b64, script, num, total, tok
            )
            out_path = os.path.join(OUT_DIR, fname)
            with open(out_path, "w", encoding="utf-8") as f:
                f.write(html)
            del html
            import gc; gc.collect()
            print(f"  ✓")
        except Exception as e:
            print(f"  ✗ ERROR: {e}")
            errors.append((code, str(e)))

    # Generate index
    print("\n[6/7] Generating admin index...")
    generate_index(csps, gen_date, ftd_str)

    print("\n[7/7] Generating consolidated circle dashboard...")
    generate_circle_dashboard(csps, circle_rows, jun_csp, lmtd_csp, apr_bc_all, may_bc_all,
                               gen_date, ftd_str, max_d_jun, daily_jun)

    # DC dashboards — one per District Coordinator (skip TBA)
    from collections import defaultdict
    dc_csp_map = defaultdict(list)
    for c in csps:
        dc = (c.get("dc") or "").strip()
        if dc and dc.upper() != "TBA":
            dc_csp_map[dc].append(c)
    if dc_csp_map:
        print(f"\n  Generating DC dashboards for {len(dc_csp_map)} DCs...")
        for dc_name_key in sorted(dc_csp_map.keys()):
            dc_csps = dc_csp_map[dc_name_key]
            dc_codes = {c["code"] for c in dc_csps}
            dc_rows = [r for r in circle_rows if r["code"] in dc_codes]
            generate_circle_dashboard(dc_csps, dc_rows, jun_csp, lmtd_csp, apr_bc_all, may_bc_all,
                                      gen_date, ftd_str, max_d_jun, daily_jun, dc_name=dc_name_key)

    print(f"\n{'='*60}")
    print(f"  Done! {total - len(errors)} dashboards generated in:")
    print(f"  {OUT_DIR}")
    if errors:
        print(f"\n  Errors ({len(errors)}):")
        for code, msg in errors[:5]:
            print(f"    {code}: {msg}")
    print("=" * 60)

def generate_index(csps, gen_date, ftd_str):
    rows = ""
    for c in csps:
        slab = c["jun_slab"] or "No Slab"
        vals = [(c["jun_pmjdy"],c["tgt_pmjdy"]),(c["jun_apy"],c["tgt_apy"]),
                (c["jun_pmjjby"],c["tgt_pmjjby"]),(c["jun_pmsby"],c["tgt_pmsby"])]
        avg_p = round(sum(pct(v,t) if t else 0 for v,t in vals)/4)
        cl = color_pct(avg_p)
        code = c["code"]
        tok  = hashlib.md5((code + os.environ.get('CSP_TOKEN_SECRET','CHANGE_ME')).encode()).hexdigest()[:8]
        link = f"dashboards/{csp_filename(code, c['name'])}?t={tok}"
        rows += f"<tr><td><a href='{link}' target='_blank'>{code}</a></td>"
        rows += f"<td><a href='{link}' target='_blank'>{c['name']}</a></td>"
        rows += f"<td>{c['category']}</td><td>{c['district']}, {c['state']}</td>"
        rows += f"<td>{c['rm']}</td><td>{slab}</td>"
        rows += f"<td style='color:{cl}'><b>{avg_p}%</b></td>"
        rows += f"<td>{c['jun_pmjdy']}/{c['tgt_pmjdy']}</td>"
        rows += f"<td>{c['jun_apy']}/{c['tgt_apy']}</td>"
        rows += f"<td>{c['jun_pmjjby']}/{c['tgt_pmjjby']}</td>"
        rows += f"<td>{c['jun_pmsby']}/{c['tgt_pmsby']}</td></tr>"
    idx_path = os.path.join(BASE_DIR, "index.html")
    page = []
    page.append("<!DOCTYPE html><html><head><meta charset='UTF-8'>")
    page.append("<meta name='viewport' content='width=device-width,initial-scale=1'>")
    page.append(f"<title>CSP Index {CIRCLE_CODE}</title><style>")
    page.append("body{font-family:sans-serif;background:#F2F6FF;font-size:12px;margin:0}")
    page.append(".hdr{background:#1B3A6B;color:#fff;padding:12px 20px}")
    page.append("table{width:100%;border-collapse:collapse;background:#fff;margin-top:8px}")
    page.append("th{background:#F1F5F9;padding:6px 8px;font-size:10px;text-align:left}")
    page.append("td{padding:5px 8px;border-bottom:1px solid #F8FAFF;font-size:11px}")
    page.append("tr:hover td{background:#EFF6FF} a{color:#2563EB;text-decoration:none}")
    page.append("input{padding:5px 10px;border:1px solid #CBD5E1;border-radius:5px;margin:8px 0;width:280px}")
    page.append("</style></head><body>")
    page.append(f"<div class='hdr'><b>CSP Admin Index - Circle {CIRCLE_CODE}</b>")
    page.append(f" | {len(csps)} Active CSPs | Generated: {gen_date} | FTD: {ftd_str}")
    page.append(f" | <a href='dashboards/circle_dashboard.html' style='color:#FBBF24;font-weight:600'>&#9646; Consolidated Dashboard</a></div>")
    page.append("<div style='padding:12px'>")
    page.append("<input id='srch' placeholder='Search by name/code/district...' oninput='flt(this.value)'>")
    page.append("<table id='t'><thead><tr>")
    for h in ["Code","Name","Category","Location","RM","DFS Slab","Avg%","PMJDY","APY","PMJJBY","PMSBY"]:
        page.append(f"<th>{h}</th>")
    page.append("</tr></thead><tbody>")
    page.append(rows)
    page.append("</tbody></table></div>")
    page.append("<script>function flt(q){")
    page.append("q=q.toLowerCase();")
    page.append("document.querySelectorAll('#t tbody tr').forEach(r=>{")
    page.append("r.style.display=r.textContent.toLowerCase().includes(q)?'':' none';});}")
    page.append("</script></body></html>")
    with open(idx_path, "w", encoding="utf-8") as f:
        f.write("\n".join(page))
    print(f"  index.html written ({len(csps)} CSPs)")

# ── 9. Circle Consolidated Dashboard ─────────────────────────────────────

def _compute_lho_subset(sub_csps, sub_rows, jun_csp, apr_bc_all, may_bc_all,
                        daily_jun, all_mtd_gtv):
    """Compute LHO-filtered data dict for circle dashboard JS."""
    def rsum(field): return sum(r[field] for r in sub_rows)
    _SLAB_THRESH = [
        (1, {"pmjdy":8,  "pmjjby":12, "pmsby":20, "apy":3}),
        (2, {"pmjdy":10, "pmjjby":14, "pmsby":25, "apy":4}),
        (3, {"pmjdy":12, "pmjjby":16, "pmsby":30, "apy":5}),
        (4, {"pmjdy":14, "pmjjby":18, "pmsby":35, "apy":6}),
        (5, {"pmjdy":30, "pmjjby":50, "pmsby":100,"apy":15}),
    ]
    def _tgt_slab_local(c):
        tach = {"pmjdy":c.get("tgt_pmjdy",0),"pmjjby":c.get("tgt_pmjjby",0),
                "pmsby":c.get("tgt_pmsby",0),"apy":c.get("tgt_apy",0)}
        cur = 0
        for slab_n, thresh in _SLAB_THRESH:
            met = sum(1 for k,v in thresh.items() if tach.get(k,0) >= v)
            if met >= 3: cur = slab_n
        return cur

    pb_count   = sum(1 for r in sub_rows if r["pb_printer"])
    matm_count = sum(1 for r in sub_rows if r["matm_status"])
    fps = [
        {"n":"PMJDY",   "tgt":rsum("t_pmjdy"),  "mtd":rsum("jun_pmjdy"), "ftd":rsum("ftd_pmjdy"), "lmtd":rsum("may_pmjdy"), "col":"#3B82F6"},
        {"n":"APY",     "tgt":rsum("t_apy"),    "mtd":rsum("jun_apy"),   "ftd":rsum("ftd_apy"),   "lmtd":rsum("may_apy"),   "col":"#10B981"},
        {"n":"PMJJBY",  "tgt":rsum("t_pmjjby"), "mtd":rsum("jun_pmjjby"),"ftd":rsum("ftd_pmjjby"),"lmtd":rsum("may_pmjjby"),"col":"#8B5CF6"},
        {"n":"PMSBY",   "tgt":rsum("t_pmsby"),  "mtd":rsum("jun_pmsby"), "ftd":rsum("ftd_pmsby"), "lmtd":rsum("may_pmsby"), "col":"#F59E0B"},
        {"n":"RD",      "tgt":rsum("t_rd"),     "mtd":rsum("jun_rd"),    "ftd":0,                  "lmtd":rsum("may_rd"),    "col":"#06B6D4"},
        {"n":"FD",      "tgt":rsum("t_fd"),     "mtd":rsum("jun_fd"),    "ftd":0,                  "lmtd":rsum("may_fd"),    "col":"#EC4899"},
        {"n":"Passbook","tgt":rsum("t_pb"),     "mtd":rsum("pb_jun"),    "ftd":rsum("ftd_pb"),      "lmtd":rsum("pb_may"),    "col":"#84CC16",
         "full":f"Passbook Printing ({pb_count} CSPs)"},
        {"n":"mATM",    "tgt":rsum("t_matm"),   "mtd":rsum("matm_jun"),  "ftd":rsum("ftd_matm"),  "lmtd":rsum("matm_may"),  "col":"#EF4444",
         "full":f"mATM Transactions ({matm_count} CSPs)"},
    ]
    for fp in fps:
        if "full" not in fp:
            fp["full"] = fp["n"]

    slab_dist = defaultdict(int)
    slab_tgt_dist = defaultdict(int)
    for c in sub_csps:
        sl, _ = build_dfs_info(c)
        slab_dist[sl] += 1
        slab_tgt_dist[_tgt_slab_local(c)] += 1
    slab_counts  = [slab_dist.get(i, 0) for i in range(6)]
    slab_targets = [slab_tgt_dist.get(i, 0) for i in range(6)]
    csps_with_slab = sum(slab_counts[1:])

    # Daily GTV: scale circle-level daily by LHO share of MTD GTV
    lho_mtd_gtv = sum(jun_csp.get(c["code"], {}).get("mtd_gtv", 0) for c in sub_csps)
    scale = (lho_mtd_gtv / all_mtd_gtv) if all_mtd_gtv else 0
    sorted_dates = sorted(daily_jun.keys())
    daily_labels = []
    daily_gtvs   = []
    for d in sorted_dates:
        dt = xl_date(d)
        daily_labels.append(fmt_date(dt, "%-d %b") if dt else str(d))
        daily_gtvs.append(round(daily_jun[d]["gtv"] * scale / 1e5, 2))

    agg_by_type = defaultdict(lambda: {"count": 0, "gtv": 0.0})
    for c in sub_csps:
        for tt, d in jun_csp.get(c["code"], {}).get("by_type", {}).items():
            agg_by_type[tt]["count"] += d["count"]
            agg_by_type[tt]["gtv"]   += d["gtv"]
    _TXN_DN = {"STDR OPEN":"FD (STDR)","STDR open":"FD (STDR)","STDR":"FD (STDR)",
               "RD Account":"RD Account Opening","RD OPEN":"RD Account Opening","RD open":"RD Account Opening",
               "AEPS ONUS Withdrawal":"AEPS W/D (ONUS)","AEPS OFFUS Withdrawal":"AEPS W/D (OFFUS)",
               "ATM Onus Withdrawal":"ATM W/D (ONUS)","ATM Offus Withdrawal":"ATM W/D (OFFUS)",
               "Initial deposit":"Initial Deposit"}
    txn_types = sorted(
        [{"type": _TXN_DN.get(tt, tt), "count": d["count"], "gtv": round(d["gtv"], 2)}
         for tt, d in agg_by_type.items() if d["count"] > 0],
        key=lambda x: -x["count"]
    )

    apr_prods = defaultdict(lambda: {"commission": 0.0, "txns": 0.0})
    may_prods = defaultdict(lambda: {"commission": 0.0, "txns": 0.0})
    for c in sub_csps:
        code = c["code"]
        for prod, d in apr_bc_all.get(code, {}).get("products", {}).items():
            apr_prods[prod]["commission"] += d["commission"]
            apr_prods[prod]["txns"]       += d["txns"]
        for prod, d in may_bc_all.get(code, {}).get("products", {}).items():
            may_prods[prod]["commission"] += d["commission"]
            may_prods[prod]["txns"]       += d["txns"]
    all_comm_prods = sorted(set(list(apr_prods.keys()) + list(may_prods.keys())),
                            key=lambda x: -may_prods[x]["commission"])
    comm = []
    for prod in all_comm_prods:
        ac = apr_prods[prod]["commission"]
        mc = may_prods[prod]["commission"]
        if ac == 0 and mc == 0: continue
        comm.append({"prod": prod[:50], "apr": round(ac,2), "may": round(mc,2),
                     "chg": round(mc-ac,2),
                     "apr_txns": int(round(apr_prods[prod]["txns"])),
                     "may_txns": int(round(may_prods[prod]["txns"]))})

    csp_perf = []
    for c in sub_csps:
        vals = [(c["jun_pmjdy"],c["tgt_pmjdy"]),(c["jun_apy"],c["tgt_apy"]),
                (c["jun_pmjjby"],c["tgt_pmjjby"]),(c["jun_pmsby"],c["tgt_pmsby"])]
        avg_p = round(sum(pct(v, t) if t else 0 for v, t in vals) / 4)
        tok   = hashlib.md5((c["code"] + os.environ.get('CSP_TOKEN_SECRET','CHANGE_ME')).encode()).hexdigest()[:8]
        fname = csp_filename(c["code"], c["name"])
        link  = f"{fname}?t={tok}"
        csp_perf.append({
            "code": c["code"], "name": c["name"],
            "district": c["district"], "rm": c["rm"],
            "link": link, "avg_p": avg_p,
            "pmjdy": c["jun_pmjdy"], "apy": c["jun_apy"],
            "pmjjby": c["jun_pmjjby"], "pmsby": c["jun_pmsby"],
        })
    top10  = sorted(csp_perf, key=lambda x: -x["avg_p"])[:10]
    bot10  = sorted(csp_perf, key=lambda x:  x["avg_p"])[:10]

    active   = []
    inactive = []
    for c in sorted(sub_csps, key=lambda x: x["name"]):
        tok  = hashlib.md5((c["code"] + os.environ.get('CSP_TOKEN_SECRET','CHANGE_ME')).encode()).hexdigest()[:8]
        fname = csp_filename(c["code"], c["name"])
        link = f"{fname}?t={tok}"
        mtd  = jun_csp.get(c["code"], {}).get("mtd_count", 0)
        comm_may = c.get("comm_may", 0) or 0
        comm_tgt = c.get("comm_jun_tgt", 0) or 0
        entry = {"code": c["code"], "name": c["name"][:28],
                 "district": c["district"], "rm": c["rm"],
                 "link": link, "mtd": mtd,
                 "comm_may": round(comm_may, 2), "comm_tgt": round(comm_tgt, 2)}
        if mtd > 0:
            active.append(entry)
        else:
            inactive.append(entry)

    return {
        "total": len(sub_csps),
        "fps": [{"n":f["n"],"tgt":f["tgt"],"mtd":f["mtd"],"ftd":f["ftd"],
                 "lmtd":f["lmtd"],"col":f["col"],"full":f["full"]} for f in fps],
        "slabs": {"counts": slab_counts, "targets": slab_targets, "with_slab": csps_with_slab},
        "daily": {"labels": daily_labels, "gtvs": daily_gtvs},
        "txn_types": txn_types,
        "comm": comm,
        "top10": top10,
        "bot10": bot10,
        "active": active,
        "inactive": inactive,
    }


def generate_circle_dashboard(csps, circle_rows, jun_csp, lmtd_csp, apr_bc_all, may_bc_all,
                               gen_date, ftd_str, max_d_jun, daily_jun, dc_name=None):
    """Admin overview dashboard — current month targets vs achievements for all CSPs (or a DC subset)."""
    # DC-specific settings
    if dc_name:
        _slug = dc_name.lower().replace(" ", "_").replace(".", "").replace("/", "_")
        _out_fname  = f"dc_{_slug}.html"
        _dash_title = f"DC Dashboard — {dc_name}"
        _dash_h1    = f"&#9646; DC Dashboard — {dc_name}"
        _dash_sub   = f"District Coordinator: {dc_name} &nbsp;|&nbsp; Circle {CIRCLE_CODE} &nbsp;|&nbsp; {{total_csps}} CSPs &nbsp;|&nbsp; {CURR_FULL}"
    else:
        _out_fname  = "circle_dashboard.html"
        _dash_title = f"Circle {CIRCLE_CODE} — Admin Dashboard"
        _dash_h1    = f"&#9646; Circle {CIRCLE_CODE} — Admin Dashboard"
        _dash_sub   = f"{COMPANY_NAME} &nbsp;|&nbsp; {NETWORK_NAME} &nbsp;|&nbsp; {{total_csps}} Active CSPs &nbsp;|&nbsp; {CURR_FULL}"

    total_csps = len(csps)
    ftd_date   = xl_date(max_d_jun)
    ftd_disp   = fmt_date(ftd_date, "%-d %b") if ftd_date else ftd_str
    mtd_disp   = (f"1-{ftd_date.day} {ftd_date.strftime('%b %Y')}") if ftd_date else "Jun 2026"
    lmtd_disp  = (f"1-{ftd_date.day} May {ftd_date.year}") if ftd_date else PREV_FULL

    def rsum(field): return sum(r[field] for r in circle_rows)
    def _sum(field): return sum(c[field] for c in csps)

    cat_counts = defaultdict(int)
    for c in csps:
        cat_counts[c["category"] or "Other"] += 1
    cat_pills = " &nbsp;|&nbsp; ".join(f"<b>{k}</b>: {v}" for k, v in sorted(cat_counts.items()) if k)

    pb_count   = sum(1 for r in circle_rows if r["pb_printer"])
    matm_count = sum(1 for r in circle_rows if r["matm_status"])

    fps = [
        {"n":"PMJDY",    "full":"PM Jan-Dhan Yojana",         "tgt":rsum("t_pmjdy"),   "ftd":rsum("ftd_pmjdy"),  "mtd":rsum("jun_pmjdy"),  "lmtd":rsum("may_pmjdy"),  "col":"#3B82F6"},
        {"n":"APY",      "full":"Atal Pension Yojana",         "tgt":rsum("t_apy"),     "ftd":rsum("ftd_apy"),    "mtd":rsum("jun_apy"),    "lmtd":rsum("may_apy"),    "col":"#10B981"},
        {"n":"PMJJBY",   "full":"PM Jeevan Jyoti Bima",        "tgt":rsum("t_pmjjby"), "ftd":rsum("ftd_pmjjby"), "mtd":rsum("jun_pmjjby"), "lmtd":rsum("may_pmjjby"), "col":"#8B5CF6"},
        {"n":"PMSBY",    "full":"PM Suraksha Bima Yojana",     "tgt":rsum("t_pmsby"),   "ftd":rsum("ftd_pmsby"),  "mtd":rsum("jun_pmsby"),  "lmtd":rsum("may_pmsby"),  "col":"#F59E0B"},
        {"n":"RD",       "full":"Recurring Deposit",            "tgt":rsum("t_rd"),      "ftd":0,                  "mtd":rsum("jun_rd"),     "lmtd":rsum("may_rd"),     "col":"#06B6D4"},
        {"n":"FD",       "full":"Fixed Deposit",                "tgt":rsum("t_fd"),      "ftd":0,                  "mtd":rsum("jun_fd"),     "lmtd":rsum("may_fd"),     "col":"#EC4899"},
        {"n":"Passbook", "full":f"Passbook Printing ({pb_count} CSPs)",          "tgt":rsum("t_pb"),    "ftd":rsum("ftd_pb"),      "mtd":rsum("pb_jun"),    "lmtd":rsum("pb_may"),     "col":"#84CC16"},
        {"n":"mATM",     "full":f"mATM Transactions ({matm_count} CSPs)",        "tgt":rsum("t_matm"),  "ftd":rsum("ftd_matm"),   "mtd":rsum("matm_jun"), "lmtd":rsum("matm_may"),   "col":"#EF4444"},
    ]

    total_tgt = sum(f["tgt"] for f in fps)
    total_mtd = sum(f["mtd"] for f in fps)
    total_ftd = sum(f["ftd"] for f in fps)
    total_bal = max(0, total_tgt - total_mtd)

    comm_may_total = _sum("comm_may")
    comm_jun_tgt   = _sum("comm_jun_tgt")
    apr_bc_total   = sum(apr_bc_all.get(c["code"], {}).get("total", 0) for c in csps)
    may_bc_total   = sum(may_bc_all.get(c["code"], {}).get("total", 0) for c in csps)
    comm_chg       = may_bc_total - apr_bc_total

    ftd_cnt  = sum(jun_csp.get(c["code"], {}).get("ftd_count", 0) for c in csps)
    mtd_cnt  = sum(jun_csp.get(c["code"], {}).get("mtd_count", 0) for c in csps)
    ftd_gtv  = sum(jun_csp.get(c["code"], {}).get("ftd_gtv",   0) for c in csps)
    mtd_gtv  = sum(jun_csp.get(c["code"], {}).get("mtd_gtv",   0) for c in csps)
    lmtd_cnt = sum(lmtd_csp.get(c["code"], {}).get("count", 0) for c in csps)
    lmtd_gtv = sum(lmtd_csp.get(c["code"], {}).get("gtv",   0) for c in csps)
    gtv_chg  = pct(mtd_gtv - lmtd_gtv, lmtd_gtv) if lmtd_gtv else 0
    cnt_chg  = pct(mtd_cnt - lmtd_cnt, lmtd_cnt) if lmtd_cnt else 0

    agg_by_type = defaultdict(lambda: {"count": 0, "gtv": 0.0})
    for c in csps:
        for tt, d in jun_csp.get(c["code"], {}).get("by_type", {}).items():
            agg_by_type[tt]["count"] += d["count"]
            agg_by_type[tt]["gtv"]   += d["gtv"]
    sorted_types = sorted(agg_by_type.items(), key=lambda x: -x[1]["count"])

    apr_prods = defaultdict(lambda: {"commission": 0.0, "txns": 0.0})
    may_prods = defaultdict(lambda: {"commission": 0.0, "txns": 0.0})
    for c in csps:
        code = c["code"]
        for prod, d in apr_bc_all.get(code, {}).get("products", {}).items():
            apr_prods[prod]["commission"] += d["commission"]
            apr_prods[prod]["txns"]       += d["txns"]
        for prod, d in may_bc_all.get(code, {}).get("products", {}).items():
            may_prods[prod]["commission"] += d["commission"]
            may_prods[prod]["txns"]       += d["txns"]
    all_comm_prods = sorted(set(list(apr_prods.keys()) + list(may_prods.keys())),
                            key=lambda x: -may_prods[x]["commission"])

    # Slab thresholds (same as build_dfs_info — 3-of-4 rule on product targets)
    _SLAB_THRESH = [
        (1, {"pmjdy":8,  "pmjjby":12, "pmsby":20, "apy":3}),
        (2, {"pmjdy":10, "pmjjby":14, "pmsby":25, "apy":4}),
        (3, {"pmjdy":12, "pmjjby":16, "pmsby":30, "apy":5}),
        (4, {"pmjdy":14, "pmjjby":18, "pmsby":35, "apy":6}),
        (5, {"pmjdy":30, "pmjjby":50, "pmsby":100,"apy":15}),
    ]
    def _tgt_slab(c):
        tach = {"pmjdy":c.get("tgt_pmjdy",0),"pmjjby":c.get("tgt_pmjjby",0),
                "pmsby":c.get("tgt_pmsby",0),"apy":c.get("tgt_apy",0)}
        cur = 0
        for slab_n, thresh in _SLAB_THRESH:
            met = sum(1 for k,v in thresh.items() if tach.get(k,0) >= v)
            if met >= 3: cur = slab_n
        return cur

    slab_dist = defaultdict(int)
    slab_tgt_dist = defaultdict(int)
    for c in csps:
        sl, _ = build_dfs_info(c)
        slab_dist[sl] += 1
        slab_tgt_dist[_tgt_slab(c)] += 1
    slab_labels  = ["No Slab","Slab-1","Slab-2","Slab-3","Slab-4","Super Slab"]
    slab_counts  = [slab_dist.get(i, 0) for i in range(6)]
    slab_targets = [slab_tgt_dist.get(i, 0) for i in range(6)]
    slab_colors  = ["#EF4444","#F59E0B","#10B981","#3B82F6","#8B5CF6","#EC4899"]
    csps_with_slab = sum(slab_counts[1:])

    csp_perf = []
    for c in csps:
        vals = [(c["jun_pmjdy"],c["tgt_pmjdy"]),(c["jun_apy"],c["tgt_apy"]),
                (c["jun_pmjjby"],c["tgt_pmjjby"]),(c["jun_pmsby"],c["tgt_pmsby"])]
        avg_p = round(sum(pct(v, t) if t else 0 for v, t in vals) / 4)
        tok   = hashlib.md5((c["code"] + os.environ.get('CSP_TOKEN_SECRET','CHANGE_ME')).encode()).hexdigest()[:8]
        csp_perf.append((c, avg_p, tok))
    top10    = sorted(csp_perf, key=lambda x: -x[1])[:10]
    bottom10 = sorted(csp_perf, key=lambda x:  x[1])[:10]

    sorted_dates = sorted(daily_jun.keys())
    daily_labels = [fmt_date(xl_date(d), "%-d %b") if xl_date(d) else str(d) for d in sorted_dates]
    daily_gtvs   = [round(daily_jun[d]["gtv"] / 1e5, 2) for d in sorted_dates]

    # ── Build HTML ────────────────────────────────────────────────────────

    prod_cards = ""
    for fp in fps:
        p   = pct(fp["mtd"], fp["tgt"]) if fp["tgt"] else 0
        bal = max(0, fp["tgt"] - fp["mtd"])
        col = "#10B981" if p >= 100 else ("#F59E0B" if p >= 60 else "#EF4444")
        bc, bt = status_badge(p)
        bar_w = min(p, 100)
        prod_cards += f"""    <div class="prod-card">
      <div style="display:flex;justify-content:space-between;align-items:center">
        <div class="prod-name">{fp['n']}</div>
        <span class="pl {bc}">{bt}</span>
      </div>
      <div style="font-size:9px;color:#94A3B8">{fp['full']}</div>
      <div class="prod-nums">
        <div class="pn-item">
          <div class="pn-label">{CURR_SHORT} Target</div>
          <div class="pn-val" style="color:#1B3A6B">{fp['tgt']:,}</div>
        </div>
        <div class="pn-item">
          <div class="pn-label">Jun MTD</div>
          <div class="pn-val" style="color:{col}">{fp['mtd']:,}</div>
        </div>
        <div class="pn-item">
          <div class="pn-label">Jun FTD</div>
          <div class="pn-val" style="color:#2563EB">{fp['ftd']:,}</div>
        </div>
      </div>
      <div class="bar-wrap"><div class="bar-fill" style="width:{bar_w}%;background:{col}"></div></div>
      <div style="display:flex;justify-content:space-between;margin-top:3px">
        <div style="font-size:10px;color:#64748B">Balance: {bal:,}</div>
        <div style="font-size:11px;font-weight:700;color:{col}">{p}% done</div>
      </div>
    </div>
"""

    fp_table_rows = ""
    for fp in fps:
        p   = pct(fp["mtd"], fp["tgt"]) if fp["tgt"] else 0
        bal = max(0, fp["tgt"] - fp["mtd"])
        col = color_pct(p)
        bc, bt = status_badge(p)
        bar_w = min(p, 100)
        fp_table_rows += f"""<tr>
  <td><b>{fp['n']}</b><div style="font-size:9px;color:#94A3B8">{fp['full']}</div></td>
  <td style="text-align:right;font-weight:600">{fp['tgt']:,}</td>
  <td style="text-align:right"><b style="color:{col}">{fp['mtd']:,}</b>
    <div class="pb"><div class="pf" style="width:{bar_w}%;background:{col}"></div></div></td>
  <td style="text-align:right;color:#2563EB">{fp['ftd']:,}</td>
  <td style="text-align:right;color:#64748B">{bal:,}</td>
  <td style="text-align:right"><b style="color:{col}">{p}%</b></td>
  <td><span class="pl {bc}">{bt}</span></td>
</tr>"""

    lmtd_cmp_rows = ""
    for fp in fps:
        chg  = fp["mtd"] - fp["lmtd"]
        chg_pct = pct(abs(chg), fp["lmtd"]) if fp["lmtd"] else 0
        up   = chg >= 0
        col  = "#10B981" if up else "#EF4444"
        arr  = "▲" if up else "▼"
        bar_lmtd = 100
        bar_mtd  = min(200, round(fp["mtd"] / fp["lmtd"] * 100)) if fp["lmtd"] else (100 if fp["mtd"] else 0)
        lmtd_cmp_rows += f"""<tr>
  <td><b>{fp['n']}</b><div style="font-size:9px;color:#94A3B8">{fp['full']}</div></td>
  <td style="text-align:right;color:#64748B">{fp['lmtd']:,}</td>
  <td style="text-align:right"><b style="color:{fp['col']}">{fp['mtd']:,}</b></td>
  <td style="text-align:right;color:{col};font-weight:600">{arr} {abs(chg):,}</td>
  <td style="text-align:right;color:{col};font-weight:700">{chg_pct}%</td>
  <td style="text-align:center;min-width:120px">
    <div style="display:flex;align-items:center;gap:3px;justify-content:center">
      <span style="font-size:9px;color:#94A3B8;width:28px;text-align:right">May</span>
      <div style="flex:1;height:8px;background:#E2E8F0;border-radius:4px;position:relative;max-width:80px">
        <div style="position:absolute;left:0;top:0;height:8px;border-radius:4px;background:#CBD5E1;width:100%"></div>
        <div style="position:absolute;left:0;top:0;height:8px;border-radius:4px;background:{fp['col']};width:{min(bar_mtd,100)}%"></div>
      </div>
      <span style="font-size:9px;color:#94A3B8;width:28px">Jun</span>
    </div>
  </td>
</tr>"""

    tgt_pills = ""
    for lbl, tgt, col in zip(slab_labels[1:], slab_targets[1:], slab_colors[1:]):
        tgt_pills += f'<div class="sp" style="background:#F1F5F9;border-color:#94A3B8;color:#475569">{lbl} Target: <b>{tgt}</b> CSPs</div>\n'
    slab_pills = ""
    for lbl, cnt, col in zip(slab_labels[1:], slab_counts[1:], slab_colors[1:]):
        slab_pills += f'<div class="sp s-done" style="background:{col}22;border-color:{col};color:{col}">{lbl}: <b>{cnt}</b> CSPs</div>\n'

    BADGE_COLORS = ["pb2","pg","pp","pa","pn","pb2","pv"]
    TXN_DISPLAY_CIRC = {
        "STDR OPEN": "FD (STDR)", "STDR open": "FD (STDR)", "STDR": "FD (STDR)",
        "RD Account": "RD Account Opening", "RD OPEN": "RD Account Opening", "RD open": "RD Account Opening",
        "AEPS ONUS Withdrawal": "AEPS W/D (ONUS)", "AEPS OFFUS Withdrawal": "AEPS W/D (OFFUS)",
        "AEPS ONUS Deposit": "AEPS Deposit", "AEPS ONUS Fund Transfer": "AEPS Fund Transfer",
        "ATM Onus Withdrawal": "ATM W/D (ONUS)", "ATM Offus Withdrawal": "ATM W/D (OFFUS)",
        "Money Transfer": "Money Transfer", "Initial deposit": "Initial Deposit",
    }
    txn_rows = ""
    for i, (raw, d) in enumerate(sorted_types):
        if d["count"] == 0: continue
        cls = BADGE_COLORS[i % len(BADGE_COLORS)]
        label = TXN_DISPLAY_CIRC.get(raw, raw)
        txn_rows += f"""<tr>
  <td><span class="pl {cls}">{label}</span></td>
  <td style="text-align:right">{d['count']:,}</td>
  <td style="text-align:right">{fmt_inr(d['gtv'])}</td>
</tr>"""

    comm_list = []
    comm_rows_html = ""
    for prod in all_comm_prods:
        ac = apr_prods[prod]["commission"]
        mc = may_prods[prod]["commission"]
        at = apr_prods[prod]["txns"]
        mt = may_prods[prod]["txns"]
        if ac == 0 and mc == 0: continue
        comm_list.append({"prod": prod[:50], "apr": ac, "may": mc, "chg": mc - ac,
                          "apr_txns": int(round(at)), "may_txns": int(round(mt))})
    growing   = [r for r in comm_list if r["chg"] > 0]
    declining = [r for r in comm_list if r["chg"] < 0]
    flat      = [r for r in comm_list if r["chg"] == 0]
    grow_val  = sum(r["chg"] for r in growing)
    decl_val  = sum(abs(r["chg"]) for r in declining)
    comm_summary_html = f"""
<div style="display:flex;gap:10px;flex-wrap:wrap;margin-bottom:10px">
  <div style="flex:1;min-width:160px;background:#D1FAE5;border:1.5px solid #10B981;border-radius:8px;padding:10px 14px">
    <div style="font-size:11px;color:#065F46;font-weight:600">&#9650; Growing Products</div>
    <div style="font-size:28px;font-weight:800;color:#059669">{len(growing)}</div>
    <div style="font-size:10px;color:#065F46">Total gain: ₹{grow_val:,.0f}</div>
  </div>
  <div style="flex:1;min-width:160px;background:#FEE2E2;border:1.5px solid #EF4444;border-radius:8px;padding:10px 14px">
    <div style="font-size:11px;color:#7F1D1D;font-weight:600">&#9660; Declining Products</div>
    <div style="font-size:28px;font-weight:800;color:#DC2626">{len(declining)}</div>
    <div style="font-size:10px;color:#7F1D1D">Total loss: ₹{decl_val:,.0f}</div>
  </div>
  <div style="flex:1;min-width:160px;background:#F1F5F9;border:1.5px solid #94A3B8;border-radius:8px;padding:10px 14px">
    <div style="font-size:11px;color:#475569;font-weight:600">&#9644; No Change</div>
    <div style="font-size:28px;font-weight:800;color:#64748B">{len(flat)}</div>
    <div style="font-size:10px;color:#475569">Commission unchanged</div>
  </div>
  <div style="flex:1;min-width:160px;background:#EFF6FF;border:1.5px solid #3B82F6;border-radius:8px;padding:10px 14px">
    <div style="font-size:11px;color:#1E3A8A;font-weight:600">&#9632; Total Products</div>
    <div style="font-size:28px;font-weight:800;color:#2563EB">{len(comm_list)}</div>
    <div style="font-size:10px;color:#1E3A8A">Apr vs May tracked</div>
  </div>
</div>"""

    for idx, row in enumerate(comm_list):
        bg   = "#D1FAE5" if row["chg"] > 0 else ("#FEE2E2" if row["chg"] < 0 else "#fff")
        sign = "▲" if row["chg"] > 0 else ("▼" if row["chg"] < 0 else "—")
        scls = "trend-up" if row["chg"] > 0 else ("trend-dn" if row["chg"] < 0 else "")
        comm_rows_html += f"""<tr style="background:{bg}">
  <td>{idx+1}</td><td>{row['prod']}</td>
  <td style="text-align:right">{row['apr_txns']:,}</td>
  <td style="text-align:right">₹{row['apr']:,.0f}</td>
  <td style="text-align:right">{row['may_txns']:,}</td>
  <td style="text-align:right">₹{row['may']:,.0f}</td>
  <td class="{scls}" style="text-align:right">{sign} ₹{abs(row['chg']):,.0f}</td>
</tr>"""

    top_rows = ""
    for c, avg_p, tok in top10:
        cl   = color_pct(avg_p)
        link = f"{csp_filename(c['code'], c['name'])}?t={tok}"
        top_rows += f"""<tr>
  <td><a href="{link}" target="_blank">{c['code']}</a></td>
  <td><a href="{link}" target="_blank">{c['name']}</a></td>
  <td>{c['district'].lower()}</td><td>{c['rm']}</td>
  <td style="text-align:right;color:{cl}"><b>{avg_p}%</b></td>
  <td style="text-align:right">{c['jun_pmjdy']}</td><td style="text-align:right">{c['jun_apy']}</td>
  <td style="text-align:right">{c['jun_pmjjby']}</td><td style="text-align:right">{c['jun_pmsby']}</td>
</tr>"""

    bot_rows = ""
    for c, avg_p, tok in bottom10:
        cl   = color_pct(avg_p)
        link = f"{csp_filename(c['code'], c['name'])}?t={tok}"
        bot_rows += f"""<tr>
  <td><a href="{link}" target="_blank">{c['code']}</a></td>
  <td><a href="{link}" target="_blank">{c['name']}</a></td>
  <td>{c['district'].lower()}</td><td>{c['rm']}</td>
  <td style="text-align:right;color:{cl}"><b>{avg_p}%</b></td>
  <td style="text-align:right">{c['jun_pmjdy']}</td><td style="text-align:right">{c['jun_apy']}</td>
  <td style="text-align:right">{c['jun_pmjjby']}</td><td style="text-align:right">{c['jun_pmsby']}</td>
</tr>"""

    # ── Inactive breakdown by days (7 / 15 / 30 / 30+) ──────────────────
    # Use max_d_jun (today's serial) to compute days since last transaction
    # Inactive = 0 MTD in June; last txn was in May (or never)
    today_serial = max_d_jun  # Excel date serial for today
    # Buckets: MTD / FTD / LMTD for each inactivity tier
    inact_buckets = {
        "7":    {"label": "7 Days Inactive",         "csps": [], "mtd": 0, "ftd": 0, "lmtd": 0},
        "15":   {"label": "15 Days Inactive",         "csps": [], "mtd": 0, "ftd": 0, "lmtd": 0},
        "30":   {"label": "30 Days Inactive",         "csps": [], "mtd": 0, "ftd": 0, "lmtd": 0},
        "30+":  {"label": "More than 30 Days Inactive","csps": [], "mtd": 0, "ftd": 0, "lmtd": 0},
    }
    # June started at serial for Jun 1 2026
    from datetime import date as _date
    JUN1_SERIAL = (_date(2026,6,1) - EXCEL_EPOCH).days

    # Active / Inactive CSP lists based on Jun MTD transaction count
    active_rows = ""
    inactive_rows = ""
    active_count = 0
    inactive_count = 0
    # MTD = CSPs active/inactive this month
    # FTD = CSPs active/inactive on today's date
    # LMTD = CSPs active/inactive last month same period
    active_mtd  = 0  # CSPs with MTD > 0
    active_ftd  = 0  # CSPs with FTD > 0
    active_lmtd = 0  # CSPs with LMTD > 0
    inact_mtd   = 0  # CSPs with MTD = 0
    inact_ftd   = 0  # CSPs with FTD = 0
    inact_lmtd  = 0  # CSPs with LMTD = 0
    for c in sorted(csps, key=lambda x: x['name']):
        tok  = hashlib.md5((c['code'] + os.environ.get('CSP_TOKEN_SECRET','CHANGE_ME')).encode()).hexdigest()[:8]
        link = f"{csp_filename(c['code'], c['name'])}?t={tok}"
        mtd  = jun_csp.get(c['code'], {}).get("mtd_count", 0)
        ftd  = jun_csp.get(c['code'], {}).get("ftd_count", 0)
        lmtd = lmtd_csp.get(c['code'], {}).get("count", 0)
        is_active = c.get("term_status", "").strip().lower() == "active"
        # Count active/inactive CSPs per period based on Terminal Status
        if is_active: active_mtd  += 1
        else:         inact_mtd   += 1
        if is_active and ftd  > 0: active_ftd  += 1
        elif not is_active:        inact_ftd   += 1
        if is_active and lmtd > 0: active_lmtd += 1
        elif not is_active:        inact_lmtd  += 1
        comm_may = c.get("comm_may", 0) or 0
        comm_tgt = c.get("comm_jun_tgt", 0) or 0
        dist = c['district'].lower()
        if is_active:
            active_count += 1
            active_rows += f"""<tr>
  <td style="text-align:center">{active_count}</td>
  <td><a href="{link}" target="_blank">{c['code']}</a></td>
  <td><a href="{link}" target="_blank">{c['name'][:28]}</a></td>
  <td>{dist}</td><td>{c['rm']}</td>
  <td style="text-align:right;color:#2563EB;font-weight:600">{mtd:,}</td>
  <td style="text-align:right;color:#059669">₹{comm_may:,.0f}</td>
  <td style="text-align:right;color:#7C3AED">₹{comm_tgt:,.0f}</td>
</tr>"""
        else:
            inactive_count += 1
            # Days inactive based on Terminal Status (not MTD)
            days_inactive = (today_serial - JUN1_SERIAL + 1) if today_serial >= JUN1_SERIAL else 0
            may_data = lmtd_csp.get(c['code'], {})
            may_mtd  = may_data.get("count", 0)
            may_ftd  = jun_csp.get(c['code'], {}).get("ftd_count", 0)
            may_lmtd = may_data.get("count", 0)
            if days_inactive <= 7:
                bkey = "7"
            elif days_inactive <= 15:
                bkey = "15"
            elif days_inactive <= 30:
                bkey = "30"
            else:
                bkey = "30+"
            inact_buckets[bkey]["csps"].append(c['code'])
            inact_buckets[bkey]["mtd"]  += mtd
            inact_buckets[bkey]["ftd"]  += may_ftd
            inact_buckets[bkey]["lmtd"] += may_lmtd
            inactive_rows += f"""<tr>
  <td style="text-align:center">{inactive_count}</td>
  <td><a href="{link}" target="_blank">{c['code']}</a></td>
  <td><a href="{link}" target="_blank">{c['name'][:28]}</a></td>
  <td>{dist}</td><td>{c['rm']}</td>
  <td style="text-align:right;color:#DC2626;font-weight:600">0</td>
  <td style="text-align:right;color:#059669">₹{comm_may:,.0f}</td>
  <td style="text-align:right;color:#7C3AED">₹{comm_tgt:,.0f}</td>
</tr>"""

    fp_json     = json.dumps([{"n":f["n"],"tgt":f["tgt"],"mtd":f["mtd"],"ftd":f["ftd"]} for f in fps])
    daily_lab_j = json.dumps(daily_labels)
    daily_gtv_j = json.dumps(daily_gtvs)
    slab_lbl_j  = json.dumps(slab_labels)
    slab_cnt_j  = json.dumps(slab_counts)
    slab_col_j  = json.dumps(slab_colors)
    slab_tgt_j  = json.dumps(slab_targets)
    comm_list_j = json.dumps(comm_list[:10])

    # ── LHO filter data ──────────────────────────────────────────────────
    all_mtd_gtv = sum(jun_csp.get(c["code"], {}).get("mtd_gtv", 0) for c in csps)
    lho_names = sorted(set(c["circle"] for c in csps if c.get("circle")))

    # "All" entry uses already-computed values
    all_fps_data = [{"n":f["n"],"tgt":f["tgt"],"mtd":f["mtd"],"ftd":f["ftd"],
                     "lmtd":f["lmtd"],"col":f["col"],"full":f["full"]} for f in fps]
    all_lho_data = {
        "All": {
            "total": total_csps,
            "fps": all_fps_data,
            "slabs": {"counts": slab_counts, "targets": slab_targets, "with_slab": csps_with_slab},
            "daily": {"labels": daily_labels, "gtvs": daily_gtvs},
            "txn_types": [{"type":tt,"count":d["count"],"gtv":round(d["gtv"],2)}
                          for tt, d in sorted_types if d["count"] > 0],
            "comm": comm_list,
            "top10": [{"code":c["code"],"name":c["name"],"district":c["district"],
                       "rm":c["rm"],"link":f"{csp_filename(c['code'],c['name'])}?t={tok}",
                       "avg_p":ap,"pmjdy":c["jun_pmjdy"],"apy":c["jun_apy"],
                       "pmjjby":c["jun_pmjjby"],"pmsby":c["jun_pmsby"]}
                      for c,ap,tok in top10],
            "bot10": [{"code":c["code"],"name":c["name"],"district":c["district"],
                       "rm":c["rm"],"link":f"{csp_filename(c['code'],c['name'])}?t={tok}",
                       "avg_p":ap,"pmjdy":c["jun_pmjdy"],"apy":c["jun_apy"],
                       "pmjjby":c["jun_pmjjby"],"pmsby":c["jun_pmsby"]}
                      for c,ap,tok in bottom10],
            "active": [{"code":c["code"],"name":c["name"][:28],"district":c["district"],
                        "rm":c["rm"],
                        "link":f"{csp_filename(c['code'],c['name'])}?t={hashlib.md5((c['code']+os.environ.get('CSP_TOKEN_SECRET','CHANGE_ME')).encode()).hexdigest()[:8]}",
                        "mtd":jun_csp.get(c["code"],{}).get("mtd_count",0),
                        "comm_may":round(c.get("comm_may",0) or 0,2),
                        "comm_tgt":round(c.get("comm_jun_tgt",0) or 0,2)}
                       for c in sorted(csps, key=lambda x: x["name"])
                       if jun_csp.get(c["code"],{}).get("mtd_count",0) > 0],
            "inactive": [{"code":c["code"],"name":c["name"][:28],"district":c["district"],
                          "rm":c["rm"],
                          "link":f"{csp_filename(c['code'],c['name'])}?t={hashlib.md5((c['code']+os.environ.get('CSP_TOKEN_SECRET','CHANGE_ME')).encode()).hexdigest()[:8]}",
                          "mtd":0,
                          "comm_may":round(c.get("comm_may",0) or 0,2),
                          "comm_tgt":round(c.get("comm_jun_tgt",0) or 0,2)}
                         for c in sorted(csps, key=lambda x: x["name"])
                         if jun_csp.get(c["code"],{}).get("mtd_count",0) == 0],
        }
    }

    # Per-LHO subsets
    csp_by_lho = defaultdict(list)
    row_by_lho = defaultdict(list)
    for c, r in zip(csps, circle_rows):
        lho = c.get("circle", "")
        if lho:
            csp_by_lho[lho].append(c)
            row_by_lho[lho].append(r)

    for lho in lho_names:
        all_lho_data[lho] = _compute_lho_subset(
            csp_by_lho[lho], row_by_lho[lho],
            jun_csp, apr_bc_all, may_bc_all, daily_jun, all_mtd_gtv
        )

    lho_data_json = json.dumps(all_lho_data)
    lho_counts = {"All": total_csps}
    for lho in lho_names:
        lho_counts[lho] = len(csp_by_lho[lho])
    lho_options_html = f'<option value="All">All (Consolidated) — {total_csps} CSPs</option>\n'
    for lho in lho_names:
        cnt = lho_counts[lho]
        lho_options_html += f'<option value="{lho}">{lho} — {cnt} CSPs</option>\n'

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_dash_title}</title>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:'Segoe UI',system-ui,sans-serif;background:#F2F6FF;color:#1E293B;font-size:13px}}
.hdr{{background:#1B3A6B;color:#fff;padding:11px 20px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:5px}}
.hdr h1{{font-size:15px;font-weight:600}}
.hdr-s{{font-size:10px;color:#90B4E0;margin-top:2px}}
.cbar{{background:#162F5A;color:#B8D0F0;padding:6px 20px;display:flex;gap:14px;font-size:11px;flex-wrap:wrap}}
.cbar b{{color:#E2EDFB}}
.dbar{{background:#EBF2FF;border-bottom:1px solid #BFDBFE;padding:5px 20px;display:flex;gap:12px;font-size:10px;color:#374151;flex-wrap:wrap;align-items:center}}
.dtag{{background:#DBEAFE;color:#1D4ED8;padding:1px 7px;border-radius:8px;font-weight:600;font-size:10px}}
.earningbar{{background:#112E58;color:#B8D0F0;padding:6px 20px;display:flex;gap:20px;font-size:11px;flex-wrap:wrap;align-items:center}}
.earn-val{{color:#FBBF24;font-size:13px;font-weight:700}}
.earn-val.green{{color:#34D399}}
.tabs{{display:flex;background:#fff;border-bottom:2px solid #E2E8F0;padding:0 16px;overflow-x:auto}}
.tab{{padding:10px 15px;font-size:12px;font-weight:500;color:#64748B;cursor:pointer;border-bottom:2.5px solid transparent;white-space:nowrap;margin-bottom:-2px}}
.tab.on{{color:#1D4ED8;border-bottom-color:#1D4ED8}}
.sec{{padding:14px 16px;display:none}}
.sec.on{{display:block}}
.sttl{{font-size:11px;font-weight:700;color:#1B3A6B;margin:14px 0 10px;letter-spacing:.4px;display:flex;align-items:center;gap:6px}}
.sttl::before{{content:'';width:3px;height:14px;background:#2563EB;border-radius:2px;flex-shrink:0}}
.kg{{display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:8px;margin-bottom:12px}}
.kc{{background:#fff;border:1px solid #E2E8F0;border-radius:8px;padding:11px;position:relative;overflow:hidden}}
.kl{{font-size:10px;color:#64748B;font-weight:500;margin-bottom:2px}}
.kv{{font-size:19px;font-weight:700;line-height:1.15}}
.ks{{font-size:10px;color:#94A3B8;margin-top:2px}}
.kb{{position:absolute;top:8px;right:8px;font-size:9px;padding:2px 6px;border-radius:7px;font-weight:600}}
.bup{{background:#D1FAE5;color:#065F46}}.bdn{{background:#FEE2E2;color:#991B1B}}
.card{{background:#fff;border:1px solid #E2E8F0;border-radius:8px;padding:12px;margin-bottom:10px}}
.ct{{font-size:11px;font-weight:600;color:#1B3A6B;margin-bottom:8px}}
.g2{{display:grid;grid-template-columns:1fr 1fr;gap:10px}}
@media(max-width:620px){{.g2{{grid-template-columns:1fr}}}}
table{{width:100%;border-collapse:collapse;font-size:11px}}
th{{background:#F1F5F9;color:#374151;padding:6px 8px;text-align:left;font-weight:600;font-size:10px;border-bottom:1px solid #E2E8F0}}
td{{padding:5px 8px;border-bottom:1px solid #F8FAFF;color:#374151;vertical-align:middle}}
tr:last-child td{{border-bottom:none}}
.pb{{background:#E2E8F0;border-radius:3px;height:5px;margin-top:3px}}
.pf{{height:5px;border-radius:3px}}
.pl{{display:inline-flex;font-size:9px;font-weight:600;padding:2px 7px;border-radius:8px}}
.pb2{{background:#DBEAFE;color:#1E40AF}}.pg{{background:#D1FAE5;color:#065F46}}
.pa{{background:#FEF3C7;color:#92400E}}.pr{{background:#FEE2E2;color:#991B1B}}
.pn{{background:#F1F5F9;color:#475569}}.pp{{background:#EDE9FE;color:#4C1D95}}
.dfs-box{{background:#F0FDF4;border:1px solid #A7F3D0;border-radius:8px;padding:11px;margin-bottom:12px}}
.dfs-slabs{{display:flex;gap:6px;flex-wrap:wrap;margin:8px 0}}
.sp{{padding:4px 10px;border-radius:12px;font-size:10px;font-weight:600;border:1.5px solid}}
.trend-up{{color:#065F46;font-weight:700}}.trend-dn{{color:#991B1B;font-weight:700}}
.stamp{{background:#EBF2FF;padding:4px 20px;font-size:9px;color:#64748B;text-align:right}}
a{{color:#2563EB;text-decoration:none}}
.prod-card{{background:#fff;border:1px solid #E2E8F0;border-radius:10px;padding:14px;display:flex;flex-direction:column;gap:7px}}
.prod-name{{font-size:14px;font-weight:800;color:#1B3A6B}}
.prod-nums{{display:grid;grid-template-columns:1fr 1fr 1fr;gap:5px;margin:4px 0}}
.pn-item{{display:flex;flex-direction:column;align-items:center;background:#F8FAFF;border-radius:6px;padding:6px 4px}}
.pn-label{{font-size:9px;color:#94A3B8;font-weight:600;text-transform:uppercase;margin-bottom:2px}}
.pn-val{{font-size:18px;font-weight:800;line-height:1.1}}
.bar-wrap{{background:#E2E8F0;border-radius:4px;height:8px;width:100%;overflow:hidden}}
.bar-fill{{height:8px;border-radius:4px}}
</style>
</head>
<body>
<div class="hdr">
  <div>
    <h1>{_dash_h1}</h1>
    <div class="hdr-s">{_dash_sub}</div>
  </div>
  <div style="text-align:right;font-size:11px;color:#90B4E0">
    Generated: <b style="color:#fff">{gen_date}</b><br>
    FTD: <b style="color:#fff">{ftd_disp}</b> &nbsp;|&nbsp; MTD: {mtd_disp}
  </div>
</div>
<div class="cbar">
  <span>Circle: <b>{CIRCLE_CODE}</b></span>
  <span>Total CSPs: <b>{total_csps}</b></span>
  <span>{cat_pills}</span>
  <span style="color:#6EE7B7">&#11044; {CURR_FULL} Consolidated Admin View</span>
</div>
<div class="dbar">
  <span><span class="dtag">FTD</span>&nbsp;{ftd_disp}</span>
  <span><span class="dtag">MTD</span>&nbsp;{mtd_disp}</span>
  <span><span class="dtag">LMTD</span>&nbsp;{lmtd_disp}</span>
  <span style="color:#94A3B8">&#9432; Circle-wide totals (<span id="lho-csp-count">{total_csps}</span> CSPs summed)</span>
</div>
<div id="lho-bar" style="background:#1B3A6B;padding:6px 16px;display:flex;align-items:center;gap:10px;flex-wrap:wrap">
  <span style="color:#90B4E0;font-size:11px;font-weight:600">Filter by LHO:</span>
  <select id="lhoSelect" onchange="switchLHO(this.value)" style="background:#162F5A;color:#E2EDFB;border:1px solid #2563EB;border-radius:6px;padding:4px 10px;font-size:12px;font-weight:600;cursor:pointer;outline:none">
    {lho_options_html}
  </select>
  <span style="color:#6EE7B7;font-size:11px;font-weight:700" id="lho-count-badge">{total_csps} CSPs</span>
</div>
<div class="earningbar">
  <span>{PREV_SHORT} Commission: <span class="earn-val">&#8377;{comm_may_total:,.0f}</span></span>
  <span style="color:#4B6A9A">|</span>
  <span>{CURR_SHORT} Commission Target: <span class="earn-val green">&#8377;{comm_jun_tgt:,.0f}</span></span>
  <span style="color:#4B6A9A">|</span>
  <span>GTV Today ({ftd_disp}): <span class="earn-val">&#8377;{fmt_inr(ftd_gtv)}</span></span>
  <span style="color:#4B6A9A">|</span>
  <span>GTV MTD: <span class="earn-val">&#8377;{fmt_inr(mtd_gtv)}</span></span>
</div>
<div class="tabs">
  <div class="tab on" onclick="sw('s1',this)">&#9685; Focus Products</div>
  <div class="tab" onclick="sw('s2',this)">&#9685; Transactions</div>
  <div class="tab" onclick="sw('s3',this)">&#9685; Commission</div>
  <div class="tab" onclick="sw('s4',this)">&#9685; CSP Rankings</div>
</div>

<div id="s1" class="sec on">
  <div class="sttl" id="fp-section-title">{CURR_FULL} — Focus Products: Target vs Achievement ({total_csps} CSPs)</div>
  <div id="fp-cards" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:10px;margin-bottom:16px">
{prod_cards}
  </div>
  <div class="sttl">{CURR_FULL} — Product-wise Summary Table</div>
  <div class="card">
    <div class="ct">All 8 Focus Products &nbsp;|&nbsp; {CURR_SHORT} Target vs Achieved vs Balance</div>
    <div style="overflow-x:auto">
    <table style="min-width:580px">
      <thead><tr>
        <th>Product</th>
        <th style="text-align:right">{CURR_SHORT} Target</th>
        <th style="text-align:right">{CURR_SHORT} MTD Achieved</th>
        <th style="text-align:right">{CURR_SHORT} FTD</th>
        <th style="text-align:right">Balance Left</th>
        <th style="text-align:right">Achievement %</th>
        <th>Status</th>
      </tr></thead>
      <tbody id="fp-table-body">{fp_table_rows}</tbody>
      <tfoot><tr style="background:#EFF6FF;font-weight:700;font-size:12px">
        <td>CIRCLE TOTAL</td>
        <td style="text-align:right">{total_tgt:,}</td>
        <td style="text-align:right">{total_mtd:,}</td>
        <td style="text-align:right">{total_ftd:,}</td>
        <td style="text-align:right">{total_bal:,}</td>
        <td style="text-align:right">{pct(total_mtd,total_tgt)}%</td>
        <td></td>
      </tr></tfoot>
    </table>
    </div>
  </div>
  <div class="sttl" id="lmtd-cmp-title">MTD vs LMTD Comparison &nbsp;|&nbsp; Jun MTD ({mtd_disp}) vs May LMTD ({lmtd_disp})</div>
  <div style="overflow-x:auto">
  <table style="min-width:560px">
    <thead><tr>
      <th>Product</th>
      <th style="text-align:right">LMTD<br><span style="font-weight:400;font-size:9px">{lmtd_disp}</span></th>
      <th style="text-align:right">MTD<br><span style="font-weight:400;font-size:9px">{mtd_disp}</span></th>
      <th style="text-align:right">Change</th>
      <th style="text-align:right">% Change</th>
      <th style="text-align:center">Trend</th>
    </tr></thead>
    <tbody id="lmtd-cmp-tbody">{lmtd_cmp_rows}</tbody>
    <tfoot><tr style="background:#EFF6FF;font-weight:700;font-size:12px">
      <td>CIRCLE TOTAL</td>
      <td style="text-align:right">{sum(f['lmtd'] for f in fps):,}</td>
      <td style="text-align:right">{total_mtd:,}</td>
      <td style="text-align:right;color:{'#10B981' if total_mtd>=sum(f['lmtd'] for f in fps) else '#EF4444'}">
        {'▲' if total_mtd>=sum(f['lmtd'] for f in fps) else '▼'} {abs(total_mtd-sum(f['lmtd'] for f in fps)):,}
      </td>
      <td style="text-align:right;color:{'#10B981' if total_mtd>=sum(f['lmtd'] for f in fps) else '#EF4444'}">
        {pct(abs(total_mtd-sum(f['lmtd'] for f in fps)), sum(f['lmtd'] for f in fps)) if sum(f['lmtd'] for f in fps) else 0}%
      </td>
      <td></td>
    </tr></tfoot>
  </table>
  </div>
  <div class="sttl">DFS Incentive Slab Distribution — {CURR_FULL}</div>
  <div class="dfs-box">
    <div style="font-size:11px;color:#065F46;font-weight:600" id="csps-with-slab-txt">{csps_with_slab} of {total_csps} CSPs have qualified for a DFS Incentive Slab this month</div>
    <div style="font-size:10px;color:#64748B;font-weight:600;margin:6px 0 2px">Target</div>
    <div class="dfs-slabs" id="slab-pills-tgt">{tgt_pills}</div>
    <div style="font-size:10px;color:#064E3B;font-weight:600;margin:6px 0 2px">Achievement</div>
    <div class="dfs-slabs" id="slab-pills-ach">{slab_pills}</div>
    <div style="position:relative;height:160px;margin-top:8px"><canvas id="slabChart"></canvas></div>
  </div>
  <div class="sttl">{CURR_FULL} — Achievement Chart (MTD vs Target)</div>
  <div class="card">
    <div style="position:relative;height:220px"><canvas id="fpChart"></canvas></div>
  </div>
</div>

<div id="s2" class="sec">
  <div class="sttl">{CURR_FULL} — Gross Transaction Value (Circle Total)</div>
  <div class="kg">
    <div class="kc" style="border-top:2.5px solid #3B82F6">
      <div class="kl">FTD GTV ({ftd_disp})</div><div class="kv">{fmt_inr(ftd_gtv)}</div>
      <div class="ks">{ftd_cnt:,} transactions</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #10B981">
      <div class="kl">MTD GTV ({mtd_disp})</div><div class="kv">{fmt_inr(mtd_gtv)}</div>
      <div class="ks">{mtd_cnt:,} transactions</div>
      <span class="kb {'bup' if gtv_chg>=0 else 'bdn'}">{'&#9650;' if gtv_chg>=0 else '&#9660;'}{abs(gtv_chg)}% vs LMTD</span>
    </div>
    <div class="kc" style="border-top:2.5px solid #8B5CF6">
      <div class="kl">LMTD GTV ({lmtd_disp})</div><div class="kv">{fmt_inr(lmtd_gtv)}</div>
      <div class="ks">{lmtd_cnt:,} transactions</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #F59E0B">
      <div class="kl">FTD Txn Count</div><div class="kv">{ftd_cnt:,}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #10B981">
      <div class="kl">MTD Txn Count</div><div class="kv">{mtd_cnt:,}</div>
      <span class="kb {'bup' if cnt_chg>=0 else 'bdn'}">{'&#9650;' if cnt_chg>=0 else '&#9660;'}{abs(cnt_chg)}% vs LMTD</span>
    </div>
    <div class="kc" style="border-top:2.5px solid #8B5CF6">
      <div class="kl">LMTD Txn Count</div><div class="kv">{lmtd_cnt:,}</div>
    </div>
  </div>
  <div class="g2">
    <div class="card">
      <div class="ct">Product-type wise Transactions (Jun MTD)</div>
      <table>
        <thead><tr><th>Product Type</th><th style="text-align:right">MTD Count</th><th style="text-align:right">MTD GTV</th></tr></thead>
        <tbody id="txn-table-body">{txn_rows}</tbody>
        <tfoot><tr style="background:#F8FAFF;font-weight:600">
          <td>TOTAL</td><td style="text-align:right">{mtd_cnt:,}</td><td style="text-align:right">{fmt_inr(mtd_gtv)}</td>
        </tr></tfoot>
      </table>
    </div>
    <div class="card">
      <div class="ct">Daily GTV Trend — {CURR_FULL} (₹ Lakhs)</div>
      <div style="position:relative;height:200px"><canvas id="gtvChart"></canvas></div>
    </div>
  </div>
</div>

<div id="s3" class="sec">
  <div class="sttl">Product-wise Commission — {LMTD_SHORT} vs {PREV_SHORT} (Circle Total)</div>
  <div class="kg">
    <div class="kc" style="border-top:2.5px solid #3B82F6">
      <div class="kl">{LMTD_SHORT} Total Commission</div><div class="kv">₹{apr_bc_total:,.0f}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #10B981">
      <div class="kl">{PREV_SHORT} Total Commission</div><div class="kv">₹{may_bc_total:,.0f}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid {'#10B981' if comm_chg>=0 else '#EF4444'}">
      <div class="kl">Change ({LMTD_SHORT} → {PREV_SHORT})</div>
      <div class="kv {'trend-up' if comm_chg>=0 else 'trend-dn'}">{'&#9650;' if comm_chg>=0 else '&#9660;'} ₹{abs(comm_chg):,.0f}</div>
    </div>
    <div class="kc" style="border-top:2.5px solid #F59E0B">
      <div class="kl">{CURR_SHORT} Commission Target</div><div class="kv">₹{comm_jun_tgt:,.0f}</div>
    </div>
  </div>
  <div class="g2">
    <div class="card">
      <div class="ct">Commission by Product — {PREV_SHORT}</div>
      <div style="position:relative;height:250px"><canvas id="commPie"></canvas></div>
    </div>
    <div class="card">
      <div class="ct">{LMTD_SHORT} vs {PREV_SHORT} Comparison</div>
      <div style="position:relative;height:250px"><canvas id="commBar"></canvas></div>
    </div>
  </div>
  <div id="comm-summary-div">{comm_summary_html}</div>
  <div style="overflow-x:auto;margin-top:10px">
    <table style="min-width:700px">
      <thead><tr>
        <th>#</th><th>Product / Transaction Type</th>
        <th style="text-align:right">{LMTD_SHORT} Txns</th><th style="text-align:right">{LMTD_SHORT} Commission</th>
        <th style="text-align:right">{PREV_SHORT} Txns</th><th style="text-align:right">{PREV_SHORT} Commission</th>
        <th style="text-align:right">Change</th>
      </tr></thead>
      <tbody id="comm-table-body">{comm_rows_html}</tbody>
    </table>
  </div>
</div>

<div id="s4" class="sec">
  <!-- Active / Inactive Summary Bar -->
  <div style="display:flex;gap:12px;margin-bottom:14px;flex-wrap:wrap;align-items:stretch">
    <div style="flex:1;min-width:220px;background:#D1FAE5;border-radius:10px;padding:14px 18px;border:1.5px solid #6EE7B7">
      <div style="font-size:11px;color:#065F46;font-weight:700">ACTIVE CSPs</div>
      <div style="font-size:30px;font-weight:800;color:#059669;margin:2px 0">{active_count}</div>
      <div style="display:flex;gap:16px;margin-top:6px">
        <div style="text-align:center"><div style="font-size:9px;color:#065F46;font-weight:700">MTD</div><div style="font-size:16px;font-weight:800;color:#059669">{active_mtd}</div></div>
        <div style="text-align:center"><div style="font-size:9px;color:#065F46;font-weight:700">FTD</div><div style="font-size:16px;font-weight:800;color:#059669">{active_ftd}</div></div>
        <div style="text-align:center"><div style="font-size:9px;color:#065F46;font-weight:700">LMTD</div><div style="font-size:16px;font-weight:800;color:#059669">{active_lmtd}</div></div>
      </div>
    </div>
    <div style="flex:1;min-width:220px;background:#FEE2E2;border-radius:10px;padding:14px 18px;border:1.5px solid #FCA5A5;cursor:pointer" onclick="document.getElementById('inact-popup').style.display='flex'">
      <div style="font-size:11px;color:#991B1B;font-weight:700">INACTIVE CSPs &#128269;</div>
      <div style="font-size:30px;font-weight:800;color:#DC2626;margin:2px 0">{inactive_count}</div>
      <div style="display:flex;gap:16px;margin-top:6px">
        <div style="text-align:center"><div style="font-size:9px;color:#991B1B;font-weight:700">MTD</div><div style="font-size:16px;font-weight:800;color:#DC2626">{inact_mtd}</div></div>
        <div style="text-align:center"><div style="font-size:9px;color:#991B1B;font-weight:700">FTD</div><div style="font-size:16px;font-weight:800;color:#DC2626">{inact_ftd}</div></div>
        <div style="text-align:center"><div style="font-size:9px;color:#991B1B;font-weight:700">LMTD</div><div style="font-size:16px;font-weight:800;color:#DC2626">{inact_lmtd}</div></div>
      </div>
    </div>
  </div>

  <!-- Inactive Breakdown Popup -->
  <div id="inact-popup" style="display:none;position:fixed;top:0;left:0;width:100%;height:100%;background:rgba(0,0,0,.55);z-index:9999;align-items:center;justify-content:center">
    <div style="background:#fff;border-radius:14px;padding:24px;max-width:700px;width:95%;max-height:80vh;overflow-y:auto;box-shadow:0 20px 60px rgba(0,0,0,.3)">
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:16px">
        <div style="font-size:15px;font-weight:700;color:#1B3A6B">&#9646; Inactive CSP Breakdown — {CURR_FULL}</div>
        <button onclick="document.getElementById('inact-popup').style.display='none'" style="background:#F1F5F9;border:none;border-radius:6px;padding:6px 14px;cursor:pointer;font-size:13px;font-weight:600">&#10005; Close</button>
      </div>
      <table style="width:100%;border-collapse:collapse;font-size:12px">
        <thead>
          <tr style="background:#1B3A6B;color:#fff">
            <th style="padding:10px 12px;text-align:left;border-radius:6px 0 0 0">Inactivity Period</th>
            <th style="padding:10px 12px;text-align:center"># CSPs</th>
            <th style="padding:10px 12px;text-align:center">MTD Txns</th>
            <th style="padding:10px 12px;text-align:center">FTD Txns</th>
            <th style="padding:10px 12px;text-align:center;border-radius:0 6px 0 0">LMTD Txns</th>
          </tr>
        </thead>
        <tbody>
          <tr style="background:#FEF3C7">
            <td style="padding:10px 12px;font-weight:700;color:#92400E;border-bottom:1px solid #FDE68A">&#128308; 7 Days Inactive</td>
            <td style="padding:10px 12px;text-align:center;font-weight:700;border-bottom:1px solid #FDE68A">{len(inact_buckets['7']['csps'])}</td>
            <td style="padding:10px 12px;text-align:center;border-bottom:1px solid #FDE68A">{inact_buckets['7']['mtd']}</td>
            <td style="padding:10px 12px;text-align:center;border-bottom:1px solid #FDE68A">{inact_buckets['7']['ftd']}</td>
            <td style="padding:10px 12px;text-align:center;border-bottom:1px solid #FDE68A">{inact_buckets['7']['lmtd']}</td>
          </tr>
          <tr style="background:#FFEDD5">
            <td style="padding:10px 12px;font-weight:700;color:#9A3412;border-bottom:1px solid #FED7AA">&#128308; 15 Days Inactive</td>
            <td style="padding:10px 12px;text-align:center;font-weight:700;border-bottom:1px solid #FED7AA">{len(inact_buckets['15']['csps'])}</td>
            <td style="padding:10px 12px;text-align:center;border-bottom:1px solid #FED7AA">{inact_buckets['15']['mtd']}</td>
            <td style="padding:10px 12px;text-align:center;border-bottom:1px solid #FED7AA">{inact_buckets['15']['ftd']}</td>
            <td style="padding:10px 12px;text-align:center;border-bottom:1px solid #FED7AA">{inact_buckets['15']['lmtd']}</td>
          </tr>
          <tr style="background:#FEE2E2">
            <td style="padding:10px 12px;font-weight:700;color:#991B1B;border-bottom:1px solid #FECACA">&#128308; 30 Days Inactive</td>
            <td style="padding:10px 12px;text-align:center;font-weight:700;border-bottom:1px solid #FECACA">{len(inact_buckets['30']['csps'])}</td>
            <td style="padding:10px 12px;text-align:center;border-bottom:1px solid #FECACA">{inact_buckets['30']['mtd']}</td>
            <td style="padding:10px 12px;text-align:center;border-bottom:1px solid #FECACA">{inact_buckets['30']['ftd']}</td>
            <td style="padding:10px 12px;text-align:center;border-bottom:1px solid #FECACA">{inact_buckets['30']['lmtd']}</td>
          </tr>
          <tr style="background:#FCE7F3">
            <td style="padding:10px 12px;font-weight:700;color:#831843">&#128308; More than 30 Days Inactive</td>
            <td style="padding:10px 12px;text-align:center;font-weight:700">{len(inact_buckets['30+']['csps'])}</td>
            <td style="padding:10px 12px;text-align:center">{inact_buckets['30+']['mtd']}</td>
            <td style="padding:10px 12px;text-align:center">{inact_buckets['30+']['ftd']}</td>
            <td style="padding:10px 12px;text-align:center">{inact_buckets['30+']['lmtd']}</td>
          </tr>
          <tr style="background:#1B3A6B;color:#fff;font-weight:700">
            <td style="padding:10px 12px;border-radius:0 0 0 6px">Total Inactive</td>
            <td style="padding:10px 12px;text-align:center">{inactive_count}</td>
            <td style="padding:10px 12px;text-align:center">0</td>
            <td style="padding:10px 12px;text-align:center">0</td>
            <td style="padding:10px 12px;text-align:center;border-radius:0 0 6px 0">—</td>
          </tr>
        </tbody>
      </table>
      <div style="margin-top:12px;font-size:10px;color:#6B7280;text-align:center">MTD/FTD/LMTD show {PREV_FULL} transaction counts for inactive CSPs</div>
    </div>
  </div>

  <div class="sttl" id="active-section-title" style="color:#059669">&#9646; Active CSPs — {CURR_FULL} ({active_count} CSPs with transactions)</div>
  <div class="card">
    <div class="ct">CSPs with MTD Transaction Count &gt; 0 — May Commission &amp; Jun Target shown</div>
    <div style="overflow-x:auto"><table style="min-width:680px">
      <thead><tr>
        <th>#</th><th>Code</th><th>Name</th><th>District</th><th>RM</th>
        <th style="text-align:right">MTD Txns</th>
        <th style="text-align:right">{PREV_SHORT} Commission</th>
        <th style="text-align:right">{CURR_SHORT} Target</th>
      </tr></thead>
      <tbody id="active-table-body">{active_rows}</tbody>
    </table></div>
  </div>

  <div class="sttl" id="inactive-section-title" style="color:#DC2626">&#9646; Inactive CSPs — {CURR_FULL} ({inactive_count} CSPs with zero transactions)</div>
  <div class="card">
    <div class="ct">CSPs with 0 MTD Transactions this month — Requires immediate follow-up</div>
    <div style="overflow-x:auto"><table style="min-width:680px">
      <thead><tr>
        <th>#</th><th>Code</th><th>Name</th><th>District</th><th>RM</th>
        <th style="text-align:right">MTD Txns</th>
        <th style="text-align:right">{PREV_SHORT} Commission</th>
        <th style="text-align:right">{CURR_SHORT} Target</th>
      </tr></thead>
      <tbody id="inactive-table-body">{inactive_rows}</tbody>
    </table></div>
  </div>
</div>

<div class="stamp">Admin dashboard generated: {gen_date} &nbsp;|&nbsp; Circle {CIRCLE_CODE} — {total_csps} CSPs &nbsp;|&nbsp; {CURR_FULL} &nbsp;|&nbsp; Targets from Calling Sheet</div>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.js"></script>
<script>
function sw(id,el){{document.querySelectorAll('.sec').forEach(s=>s.classList.remove('on'));document.querySelectorAll('.tab').forEach(t=>t.classList.remove('on'));document.getElementById(id).classList.add('on');el.classList.add('on');}}
Chart.defaults.font.size=9;Chart.defaults.plugins.legend.labels.boxWidth=9;
const slabChart=new Chart(document.getElementById('slabChart'),{{type:'bar',data:{{labels:{slab_lbl_j},datasets:[{{label:'Total CSPs (Target)',data:{slab_tgt_j},backgroundColor:'rgba(226,232,240,0.6)',borderColor:'#CBD5E1',borderWidth:1,borderRadius:4}},{{label:'Achieved',data:{slab_cnt_j},backgroundColor:{slab_col_j}.map(c=>c+'BB'),borderColor:{slab_col_j},borderWidth:1,borderRadius:4}}]}},options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{display:true,position:'top'}}}},scales:{{y:{{title:{{display:true,text:'No. of CSPs'}}}}}}}}}});
const FP={fp_json};
const fpChart=new Chart(document.getElementById('fpChart'),{{type:'bar',data:{{labels:FP.map(f=>f.n),datasets:[{{label:"{CURR_SHORT} Target",data:FP.map(f=>f.tgt),backgroundColor:'rgba(226,232,240,0.9)',borderWidth:0,borderRadius:3}},{{label:"{CURR_SHORT} MTD",data:FP.map(f=>f.mtd),backgroundColor:FP.map(f=>f.mtd/Math.max(f.tgt,1)>=1?'#10B981':f.mtd/Math.max(f.tgt,1)>=0.6?'#F59E0B':'#EF4444'),borderWidth:0,borderRadius:3}},{{label:"{CURR_SHORT} FTD",data:FP.map(f=>f.ftd),backgroundColor:'rgba(37,99,235,0.35)',borderWidth:0,borderRadius:2}}]}},options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{display:true,position:'top'}}}},scales:{{x:{{ticks:{{maxRotation:20}}}},y:{{}}}}}}}});
const gtvChart=new Chart(document.getElementById('gtvChart'),{{type:'line',data:{{labels:{daily_lab_j},datasets:[{{label:'GTV (₹ Lakhs)',data:{daily_gtv_j},borderColor:'#2563EB',backgroundColor:'rgba(37,99,235,0.07)',fill:true,tension:0.3,pointRadius:3}}]}},options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{display:false}}}},scales:{{y:{{title:{{display:true,text:'₹ Lakhs'}}}}}}}}}});
const COMM={comm_list_j};
let commPieChart=null,commBarChart=null;
if(COMM.length>0){{commPieChart=new Chart(document.getElementById('commPie'),{{type:'doughnut',data:{{labels:COMM.map(r=>r.prod.substring(0,22)),datasets:[{{data:COMM.map(r=>r.may),backgroundColor:['#3B82F6','#10B981','#F59E0B','#EF4444','#8B5CF6','#06B6D4','#EC4899','#84CC16','#F97316','#64748B'],borderWidth:1}}]}},options:{{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{position:'right',labels:{{font:{{size:8}},boxWidth:8}}}}}}}}}}); commBarChart=new Chart(document.getElementById('commBar'),{{type:'bar',data:{{labels:COMM.map(r=>r.prod.substring(0,20)),datasets:[{{label:"{LMTD_SHORT}",data:COMM.map(r=>r.apr),backgroundColor:'rgba(226,232,240,0.9)',borderRadius:2}},{{label:"{PREV_SHORT}",data:COMM.map(r=>r.may),backgroundColor:'rgba(37,99,235,0.7)',borderRadius:2}}]}},options:{{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{{legend:{{position:'top'}}}},scales:{{x:{{title:{{display:true,text:'₹'}}}},y:{{ticks:{{font:{{size:8}}}}}}}}}}}}); }}

function _pct(v,t){{return t?Math.round(v/t*100):0;}}
function _col(p){{return p>=100?'#10B981':p>=60?'#F59E0B':'#EF4444';}}
function _badge(p){{return p>=100?['pg','On Track']:p>=60?['pa','In Progress']:['pr','Behind'];}}
function _inr(v){{if(v>=1e7)return (v/1e7).toFixed(2)+' Cr';if(v>=1e5)return (v/1e5).toFixed(2)+' L';if(v>=1e3)return (v/1e3).toFixed(1)+' K';return v.toFixed(0);}}
function _renderFpCards(fps){{let h='';for(const fp of fps){{const p=_pct(fp.mtd,fp.tgt),bal=Math.max(0,fp.tgt-fp.mtd),col=_col(p),bw=Math.min(p,100);const [bc,bt]=_badge(p);h+=`<div class="prod-card"><div style="display:flex;justify-content:space-between;align-items:center"><div class="prod-name">${{fp.n}}</div><span class="pl ${{bc}}">${{bt}}</span></div><div style="font-size:9px;color:#94A3B8">${{fp.full}}</div><div class="prod-nums"><div class="pn-item"><div class="pn-label">{CURR_SHORT} Target</div><div class="pn-val" style="color:#1B3A6B">${{fp.tgt.toLocaleString()}}</div></div><div class="pn-item"><div class="pn-label">{CURR_SHORT} MTD</div><div class="pn-val" style="color:${{col}}">${{fp.mtd.toLocaleString()}}</div></div><div class="pn-item"><div class="pn-label">{CURR_SHORT} FTD</div><div class="pn-val" style="color:#2563EB">${{fp.ftd.toLocaleString()}}</div></div></div><div class="bar-wrap"><div class="bar-fill" style="width:${{bw}}%;background:${{col}}"></div></div><div style="display:flex;justify-content:space-between;margin-top:3px"><div style="font-size:10px;color:#64748B">Balance: ${{bal.toLocaleString()}}</div><div style="font-size:11px;font-weight:700;color:${{col}}">${{p}}% done</div></div></div>`;}}return h;}}
function _renderFpTable(fps){{let h='';for(const fp of fps){{const p=_pct(fp.mtd,fp.tgt),bal=Math.max(0,fp.tgt-fp.mtd),col=_col(p),bw=Math.min(p,100);const [bc,bt]=_badge(p);h+=`<tr><td><b>${{fp.n}}</b><div style="font-size:9px;color:#94A3B8">${{fp.full}}</div></td><td style="text-align:right;font-weight:600">${{fp.tgt.toLocaleString()}}</td><td style="text-align:right"><b style="color:${{col}}">${{fp.mtd.toLocaleString()}}</b><div class="pb"><div class="pf" style="width:${{bw}}%;background:${{col}}"></div></div></td><td style="text-align:right;color:#2563EB">${{fp.ftd.toLocaleString()}}</td><td style="text-align:right;color:#64748B">${{bal.toLocaleString()}}</td><td style="text-align:right"><b style="color:${{col}}">${{p}}%</b></td><td><span class="pl ${{bc}}">${{bt}}</span></td></tr>`;}}return h;}}
function _renderLmtdTable(fps){{let h='';for(const fp of fps){{const chg=fp.mtd-fp.lmtd,up=chg>=0,col=up?'#10B981':'#EF4444',arr=up?'▲':'▼';const chgPct=fp.lmtd?Math.round(Math.abs(chg)/fp.lmtd*100):0;const barMtd=fp.lmtd?Math.min(200,Math.round(fp.mtd/fp.lmtd*100)):(fp.mtd?100:0);h+=`<tr><td><b>${{fp.n}}</b><div style="font-size:9px;color:#94A3B8">${{fp.full}}</div></td><td style="text-align:right;color:#64748B">${{fp.lmtd.toLocaleString()}}</td><td style="text-align:right"><b style="color:${{fp.col}}">${{fp.mtd.toLocaleString()}}</b></td><td style="text-align:right;color:${{col}};font-weight:600">${{arr}} ${{Math.abs(chg).toLocaleString()}}</td><td style="text-align:right;color:${{col}};font-weight:700">${{chgPct}}%</td><td style="text-align:center;min-width:120px"><div style="display:flex;align-items:center;gap:3px;justify-content:center"><span style="font-size:9px;color:#94A3B8;width:28px;text-align:right">May</span><div style="flex:1;height:8px;background:#E2E8F0;border-radius:4px;position:relative;max-width:80px"><div style="position:absolute;left:0;top:0;height:8px;border-radius:4px;background:#CBD5E1;width:100%"></div><div style="position:absolute;left:0;top:0;height:8px;border-radius:4px;background:${{fp.col}};width:${{Math.min(barMtd,100)}}%"></div></div><span style="font-size:9px;color:#94A3B8;width:28px">Jun</span></div></td></tr>`;}}return h;}}
function _renderSlabPills(targets,counts){{const labs={slab_lbl_j}.slice(1),cols={slab_col_j}.slice(1);let tgt='',ach='';for(let i=0;i<labs.length;i++){{tgt+=`<div class="sp" style="background:#F1F5F9;border-color:#94A3B8;color:#475569">${{labs[i]}} Target: <b>${{targets[i+1]}}</b> CSPs</div>`;ach+=`<div class="sp s-done" style="background:${{cols[i]}}22;border-color:${{cols[i]}};color:${{cols[i]}}">${{labs[i]}}: <b>${{counts[i+1]}}</b> CSPs</div>`;}}return [tgt,ach];}}
function _renderTxnRows(txn_types){{const BC=["pb2","pg","pp","pa","pn","pb2","pv"];let h='';txn_types.forEach((d,i)=>{{const cls=BC[i%BC.length];h+=`<tr><td><span class="pl ${{cls}}">${{d.type}}</span></td><td style="text-align:right">${{d.count.toLocaleString()}}</td><td style="text-align:right">${{_inr(d.gtv)}}</td></tr>`;}}); return h;}}
function _renderCommSummary(comm){{const g=comm.filter(r=>r.chg>0),dc=comm.filter(r=>r.chg<0),fl=comm.filter(r=>r.chg===0);const gv=g.reduce((s,r)=>s+r.chg,0),dv=dc.reduce((s,r)=>s+Math.abs(r.chg),0);return `<div style="display:flex;gap:10px;flex-wrap:wrap;margin-bottom:10px"><div style="flex:1;min-width:160px;background:#D1FAE5;border:1.5px solid #10B981;border-radius:8px;padding:10px 14px"><div style="font-size:11px;color:#065F46;font-weight:600">&#9650; Growing Products</div><div style="font-size:28px;font-weight:800;color:#059669">${{g.length}}</div><div style="font-size:10px;color:#065F46">Total gain: ₹${{gv.toLocaleString('en-IN',{{maximumFractionDigits:0}})}}</div></div><div style="flex:1;min-width:160px;background:#FEE2E2;border:1.5px solid #EF4444;border-radius:8px;padding:10px 14px"><div style="font-size:11px;color:#7F1D1D;font-weight:600">&#9660; Declining Products</div><div style="font-size:28px;font-weight:800;color:#DC2626">${{dc.length}}</div><div style="font-size:10px;color:#7F1D1D">Total loss: ₹${{dv.toLocaleString('en-IN',{{maximumFractionDigits:0}})}}</div></div><div style="flex:1;min-width:160px;background:#F1F5F9;border:1.5px solid #94A3B8;border-radius:8px;padding:10px 14px"><div style="font-size:11px;color:#475569;font-weight:600">&#9644; No Change</div><div style="font-size:28px;font-weight:800;color:#64748B">${{fl.length}}</div><div style="font-size:10px;color:#475569">Commission unchanged</div></div><div style="flex:1;min-width:160px;background:#EFF6FF;border:1.5px solid #3B82F6;border-radius:8px;padding:10px 14px"><div style="font-size:11px;color:#1E3A8A;font-weight:600">&#9632; Total Products</div><div style="font-size:28px;font-weight:800;color:#2563EB">${{comm.length}}</div><div style="font-size:10px;color:#1E3A8A">Apr vs May tracked</div></div></div>`;}}
function _renderCommTable(comm){{let h='';comm.forEach((row,idx)=>{{const bg=row.chg>0?'#D1FAE5':row.chg<0?'#FEE2E2':'#fff';const sign=row.chg>0?'▲':row.chg<0?'▼':'—';const scls=row.chg>0?'trend-up':row.chg<0?'trend-dn':'';h+=`<tr style="background:${{bg}}"><td>${{idx+1}}</td><td>${{row.prod}}</td><td style="text-align:right">${{row.apr_txns.toLocaleString()}}</td><td style="text-align:right">₹${{row.apr.toLocaleString('en-IN',{{maximumFractionDigits:0}})}}</td><td style="text-align:right">${{row.may_txns.toLocaleString()}}</td><td style="text-align:right">₹${{row.may.toLocaleString('en-IN',{{maximumFractionDigits:0}})}}</td><td class="${{scls}}" style="text-align:right">${{sign}} ₹${{Math.abs(row.chg).toLocaleString('en-IN',{{maximumFractionDigits:0}})}}</td></tr>`;}}); return h;}}
function _renderRankRows(list){{const cf=p=>p>=100?'#10B981':p>=60?'#F59E0B':'#EF4444';let h='';for(const r of list){{h+=`<tr><td><a href="${{r.link}}" target="_blank">${{r.code}}</a></td><td><a href="${{r.link}}" target="_blank">${{r.name}}</a></td><td>${{r.district.toLowerCase()}}</td><td>${{r.rm}}</td><td style="text-align:right;color:${{cf(r.avg_p)}}"><b>${{r.avg_p}}%</b></td><td style="text-align:right">${{r.pmjdy}}</td><td style="text-align:right">${{r.apy}}</td><td style="text-align:right">${{r.pmjjby}}</td><td style="text-align:right">${{r.pmsby}}</td></tr>`;}}return h;}}
function _renderActiveRows(list){{let h='',n=0;for(const r of list){{n++;h+=`<tr><td style="text-align:center">${{n}}</td><td><a href="${{r.link}}" target="_blank">${{r.code}}</a></td><td><a href="${{r.link}}" target="_blank">${{r.name}}</a></td><td>${{r.district.toLowerCase()}}</td><td>${{r.rm}}</td><td style="text-align:right;color:#2563EB;font-weight:600">${{r.mtd.toLocaleString()}}</td><td style="text-align:right;color:#059669">₹${{r.comm_may.toLocaleString('en-IN',{{maximumFractionDigits:0}})}}</td><td style="text-align:right;color:#7C3AED">₹${{r.comm_tgt.toLocaleString('en-IN',{{maximumFractionDigits:0}})}}</td></tr>`;}}return h;}}
function _renderInactiveRows(list){{let h='',n=0;for(const r of list){{n++;h+=`<tr><td style="text-align:center">${{n}}</td><td><a href="${{r.link}}" target="_blank">${{r.code}}</a></td><td><a href="${{r.link}}" target="_blank">${{r.name}}</a></td><td>${{r.district.toLowerCase()}}</td><td>${{r.rm}}</td><td style="text-align:right;color:#DC2626;font-weight:600">0</td><td style="text-align:right;color:#059669">₹${{r.comm_may.toLocaleString('en-IN',{{maximumFractionDigits:0}})}}</td><td style="text-align:right;color:#7C3AED">₹${{r.comm_tgt.toLocaleString('en-IN',{{maximumFractionDigits:0}})}}</td></tr>`;}}return h;}}
const LHO_DATA={lho_data_json};
function switchLHO(lho){{
  const d=LHO_DATA[lho];if(!d)return;const n=d.total;
  document.getElementById('lho-csp-count').textContent=n;
  document.getElementById('lho-count-badge').textContent=n+' CSPs';
  // Focus Products
  try{{
    document.getElementById('fp-section-title').textContent='{CURR_FULL} — Focus Products: Target vs Achievement ('+n+' CSPs)';
    document.getElementById('fp-cards').innerHTML=_renderFpCards(d.fps);
    document.getElementById('fp-table-body').innerHTML=_renderFpTable(d.fps);
    document.getElementById('lmtd-cmp-tbody').innerHTML=_renderLmtdTable(d.fps);
    const [tp,ap]=_renderSlabPills(d.slabs.targets,d.slabs.counts);
    document.getElementById('slab-pills-tgt').innerHTML=tp;
    document.getElementById('slab-pills-ach').innerHTML=ap;
    document.getElementById('csps-with-slab-txt').textContent=d.slabs.with_slab+' of '+n+' CSPs have qualified for a DFS Incentive Slab this month';
    slabChart.data.datasets[0].data=d.slabs.targets;slabChart.data.datasets[1].data=d.slabs.counts;slabChart.update();
    fpChart.data.datasets[0].data=d.fps.map(f=>f.tgt);fpChart.data.datasets[1].data=d.fps.map(f=>f.mtd);fpChart.data.datasets[1].backgroundColor=d.fps.map(f=>_col(_pct(f.mtd,f.tgt)));fpChart.data.datasets[2].data=d.fps.map(f=>f.ftd);fpChart.update();
  }}catch(e){{console.error('FP section error:',e);}}
  // Transactions
  try{{
    gtvChart.data.labels=d.daily.labels;gtvChart.data.datasets[0].data=d.daily.gtvs;gtvChart.update();
    document.getElementById('txn-table-body').innerHTML=_renderTxnRows(d.txn_types);
  }}catch(e){{console.error('Txn section error:',e);}}
  // Commission
  try{{
    document.getElementById('comm-summary-div').innerHTML=_renderCommSummary(d.comm);
    document.getElementById('comm-table-body').innerHTML=_renderCommTable(d.comm);
    const top10c=d.comm.slice(0,10);
    if(commPieChart){{commPieChart.data.labels=top10c.map(r=>r.prod.substring(0,22));commPieChart.data.datasets[0].data=top10c.map(r=>r.may);commPieChart.update();}}
    if(commBarChart){{commBarChart.data.labels=top10c.map(r=>r.prod.substring(0,20));commBarChart.data.datasets[0].data=top10c.map(r=>r.apr);commBarChart.data.datasets[1].data=top10c.map(r=>r.may);commBarChart.update();}}
  }}catch(e){{console.error('Comm section error:',e);}}
  // CSP Rankings
  try{{
    document.getElementById('active-section-title').innerHTML='&#9646; Active CSPs — {CURR_FULL} ('+d.active.length+' CSPs with transactions)';
    document.getElementById('inactive-section-title').innerHTML='&#9646; Inactive CSPs — {CURR_FULL} ('+d.inactive.length+' CSPs with zero transactions)';
    document.getElementById('top-rows-body').innerHTML=_renderRankRows(d.top10);
    document.getElementById('bot-rows-body').innerHTML=_renderRankRows(d.bot10);
    document.getElementById('active-table-body').innerHTML=_renderActiveRows(d.active);
    document.getElementById('inactive-table-body').innerHTML=_renderInactiveRows(d.inactive);
  }}catch(e){{console.error('Rankings section error:',e);}}
}}
</script>
</body></html>"""

    out_path = os.path.join(OUT_DIR, _out_fname)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"  {_out_fname} written ({total_csps} CSPs)")

if __name__ == "__main__":
    main()

