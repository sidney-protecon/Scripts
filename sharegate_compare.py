#!/usr/bin/env python3
"""
Sharegate Migration Comparison Tool
=====================================
Compares a master mailbox list (Shared_Mailboxes-OneList.xlsx) against
all Sharegate ZIP log files and produces an Excel report showing:

  Sheet 1 – 📊 Summary          : Counts / percentages for every match outcome
  Sheet 2 – ✅ Matched & Done    : In list + found in Sharegate logs (Completed/Partial/Cancelled/In-Progress)
  Sheet 3 – ⏳ Not Yet Started   : In list but NO Sharegate log found for that mailbox
  Sheet 4 – ❓ Sharegate Only    : In Sharegate logs but NOT in the master list
  Sheet 5 – 🔁 Re-migration Log  : Mailboxes that appear in >1 Sharegate ZIP

MATCHING STRATEGY:
  Primary   : list.srcupn (lowercase)  == sharegate.source_email (lowercase)
  Secondary : list.srcsmtp (lowercase) == sharegate.source_email (lowercase)
  Tertiary  : local-part match (username before @) — flagged as "fuzzy"

  Duplicates in the list (same srcupn on multiple rows) are handled:
  both rows are shown with a note.

Usage:
    python sharegate_compare.py
    python sharegate_compare.py
        --list    "C:/path/to/Shared_Mailboxes-OneList.xlsx"
        --folder  "C:/path/to/ZIPs"
        --output  comparison_report.xlsx

Requirements:
    pip install pandas openpyxl
"""

import argparse
import re
import sys
import zipfile
from collections import Counter, defaultdict
from io import StringIO
from pathlib import Path
from datetime import datetime
try:
    from override_module import load_overrides, apply_overrides
except ImportError:
    def load_overrides(p): return {}
    def apply_overrides(r, o): return r

# Status priority for dedup tiebreaking: lower number = higher priority = kept
_STATUS_PRIORITY = {
    "Completed":   0,
    "Partial":     1,
    "In Progress": 2,
    "Cancelled":   3,
    "Failed":      3,
    "Unknown":     4,
}

try:
    import pandas as pd
except ImportError:
    print("ERROR: pip install pandas openpyxl"); sys.exit(1)
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: pip install openpyxl"); sys.exit(1)


# ═══════════════════════════════════════════════
# Colour palette
# ═══════════════════════════════════════════════
C = {
    "hdr_bg":      "1F2937",
    "hdr_fg":      "F9FAFB",
    "sec_bg":      "374151",
    "sec_fg":      "E5E7EB",
    "matched":     "D1FAE5",
    "matched_dk":  "065F46",
    "pending":     "FEF9C3",
    "pending_dk":  "78350F",
    "sg_only":     "E0E7FF",
    "sg_only_dk":  "3730A3",
    "cancelled":   "FEE2E2",
    "cancelled_dk":"991B1B",
    "inprog":      "DBEAFE",
    "inprog_dk":   "1E40AF",
    "partial":     "FEF3C7",
    "partial_dk":  "92400E",
    "staging":     "F3E8FF",
    "staging_dk":  "6B21A8",
    "full_scope":  "D1FAE5",
    "bounded":     "FEF9C3",
    "fuzzy":       "FFF7ED",
    "fuzzy_dk":    "C2410C",
    "white":       "FFFFFF",
    "alt":         "F8FAFC",
    "border":      "CBD5E1",
    "remig":       "E0E7FF",
    "remig_dk":    "3730A3",
}

STATUS_BG = {
    "Completed":   (C["matched"],   C["matched_dk"]),
    "In Progress": (C["inprog"],    C["inprog_dk"]),
    "Cancelled":   (C["cancelled"], C["cancelled_dk"]),
    "Failed":      (C["cancelled"], C["cancelled_dk"]),
    "Partial":     (C["partial"],   C["partial_dk"]),
    "Unknown":     ("F1F5F9",       "475569"),
}

SCOPE_BG = {
    "full":         (C["full_scope"], C["matched_dk"]),
    "date-bounded": (C["bounded"],    C["partial_dk"]),
    "no-mail":      (C["cancelled"],  C["cancelled_dk"]),
    "unknown":      ("F1F5F9",        "6B7280"),
}


# ═══════════════════════════════════════════════
# Parsing helpers (shared with other scripts)
# ═══════════════════════════════════════════════

def parse_copy_options(text):
    if not isinstance(text, str) or not text.strip():
        return {}
    clean = text.replace('\t', '\n')
    patterns = {
        "copy_mail":         r"Copy mail[:\s]+(True|False)",
        "mail_range_start":  r"Mail time range start[:\s]+([^\n]+)",
        "mail_range_end":    r"Mail time range end[:\s]+([^\n]+)",
        "copy_deleted_mail": r"Copy deleted mail[:\s]+(True|False)",
        "copy_junk_mail":    r"Copy junk mail[:\s]+(True|False)",
        "copy_archive":      r"Copy In-Place Archive[:\s]+(True|False)",
        "copy_contacts":     r"Copy contacts[:\s]+(True|False)",
        "copy_rules":        r"Copy rules[:\s]+(True|False)",
        "copy_calendars":    r"Copy calendars[:\s]+(True|False)",
        "operation_id":      r"Operation Id[:\s]+([^\n]+)",
    }
    result = {}
    for key, pat in patterns.items():
        m = re.search(pat, clean, re.IGNORECASE | re.MULTILINE)
        if m:
            result[key] = m.group(1).strip()
    return result


def bool_val(opts, key):
    v = opts.get(key, "").lower()
    if v == "true":  return True
    if v == "false": return False
    return None


def mail_range_label(opts):
    if not opts:
        return "Not available"
    if not bool_val(opts, "copy_mail"):
        return "Mail not copied"
    start = opts.get("mail_range_start", "").strip()
    end   = opts.get("mail_range_end",   "").strip()
    if start.lower() in ("beginning of time", "all", "", "beginning"):
        if end.lower() in ("today", "now", "end of time", ""):
            return "Full history (all mail)"
        end_display = re.sub(r'T\d{2}:\d{2}:\d{2}Z?$', '', end).strip()
        return f"All mail up to {end_display}"
    days_str = ""
    # FIX A: include ISO 8601 with time+Z (e.g. 2025-10-26T15:36:50Z)
    for fmt in ("%Y-%m-%dT%H:%M:%SZ", "%Y-%m-%dT%H:%M:%S",
                "%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%m-%d-%Y"):
        try:
            days = (datetime.now() - datetime.strptime(start, fmt)).days
            days_str = f" (~{days:,} days)"
            break
        except ValueError:
            continue
    return (f"From {start} → Today{days_str}"
            if end.lower() in ("today", "now", "")
            else f"Date range: {start} → {end}")


def scope_bucket(label):
    if label == "Full history (all mail)": return "full"
    if label == "Mail not copied":         return "no-mail"
    if label == "Not available":           return "unknown"
    return "date-bounded"


def scope_display(label):
    if label == "Full history (all mail)": return "Full History"
    if label == "Not available":           return "Unknown"
    m = re.search(r'~([\d,]+)\s*days', label)
    if m:  return f"Date-Bounded ({m.group(1)} days)"
    if scope_bucket(label) == "date-bounded": return "Date-Bounded"
    return label


def is_staging(dest_email):
    return bool(re.search(r'@[\w.]*-staging\.', str(dest_email), re.IGNORECASE))


def determine_status(row, meta_details=""):
    """
    Maps Sharegate status values to display status.

    "Copying" = Processing with NO cancellation signal and NO Ended date.
                This means Sharegate was actively copying at export time —
                equivalent to "Copying" shown in the Sharegate Tasks UI.
    "Cancelled" = Processing/Incomplete WITH cancellation signal,
                  OR direct Cancelled/Canceled in row status.
    """
    s      = str(row.get("Status", "")).strip().lower()
    detail = str(row.get("Details", "")).lower() + meta_details.lower()
    ended  = str(row.get("Ended", "")).strip()
    ended_blank = ended in ("", " ", "nan", "NaT")
    cancelled_in_meta = "operation was cancelled" in detail or "cancelled" in detail

    if "incomplete" in s:
        return "Cancelled"
    if "cancelled" in s or "canceled" in s:
        return "Cancelled"
    if "processing" in s or "in progress" in s or "progress" in s:
        if cancelled_in_meta:
            return "Cancelled"
        # No cancel signal + no Ended date = actively copying right now
        if ended_blank:
            return "Copying"
        # Has an Ended date but no cancel signal = completed normally
        return "Completed"
    if "completed with errors" in s or "partial" in s:
        return "Partial"
    if "completed" in s or "success" in s:
        return "Completed"
    if "fail" in s or "error" in s:
        return "Failed"
    return "Unknown"




def parse_dt(s):
    s = str(s).strip()
    for fmt in ("%Y-%m-%d %I:%M:%S %p", "%Y-%m-%d %H:%M:%S",
                "%m/%d/%Y %I:%M:%S %p", "%m/%d/%Y %H:%M:%S"):
        try: return datetime.strptime(s, fmt)
        except ValueError: continue
    return None


def normalise_server(name):
    """
    Collapse SERVER_N / SERVER_N / SERVER N → SERVERN to unify inconsistent
    naming across ZIP filename styles (underscore, space, or no separator).
    """
    name = re.sub(r"(?i)^(SERVER)_([0-9])", r"\1\2", name)   # underscore
    name = re.sub(r"(?i)^(SERVER)\s+([0-9])", r"\1\2", name) # space
    return name


def extract_server(zip_name):
    """
    Handles all delimiter variants AND filenames with descriptive words
    like "cancelled" between the server name and "Copy".
      260419-1_-_server4_-_Copy...            → SERVER4
      260420-1_-_server_4_-_Copy...            → SERVER4
      260422-1_-_server9_-_cancelled_-_Copy... → SERVER9
      260424-2 - server24 - Copy...            → SERVER24
      260421-1b_-_server8_-_Copy...            → SERVER8  ("b" suffix handled)
    """
    stripped = re.sub(r"^\d{6}-\d+[a-z]?\s*[-_]+\s*", "", zip_name)
    m = re.match(
        r"^([\w. _-]+?)\s*[-_]+\s*(?:Copy|copy|COPY|cancelled|canceled|Cancelled|Canceled)",
        stripped, re.IGNORECASE
    )
    raw = m.group(1).strip("_- ").upper() if m else None
    if not raw:
        m2 = re.search(r"(server[\w_-]*|srv[\w_-]*)", zip_name, re.IGNORECASE)
        raw = m2.group(1).strip("_- ").upper() if m2 else "Unknown"
    return normalise_server(raw)




def extract_sort_key(name):
    m = re.match(r"^(\d{6}-\d+)", name)
    return m.group(1) if m else name


def find_in_zip(zf, pattern):
    for name in zf.namelist():
        if pattern.lower() in name.lower(): return name
    return None


def read_csv_zip(zf, filename):
    try:
        with zf.open(filename) as f:
            return pd.read_csv(StringIO(f.read().decode("utf-8-sig", errors="replace")),
                               low_memory=False)
    except Exception as e:
        print(f"  [WARN] {filename}: {e}")
        return None


# ═══════════════════════════════════════════════
# Load master list
# ═══════════════════════════════════════════════

def load_master_list(path):
    """
    Returns a list of dicts, one per row in the master Excel file.
    Builds lookup indexes keyed on lower-case email for fast matching.
    """
    print(f"Loading master list: {path}")
    df = pd.read_excel(path, header=0)

    # Normalise column names (strip whitespace)
    df.columns = [c.strip() for c in df.columns]

    records = []
    for _, row in df.iterrows():
        srcupn  = str(row.get("srcupn",  "") or "").strip()
        srcsmtp = str(row.get("srcsmtp", "") or "").strip()
        dstsmtp = str(row.get("DSTSMTP", "") or "").strip()
        records.append({
            "platform":     str(row.get("Platform", "") or "").strip(),
            "srcupn":       srcupn,
            "srcsmtp":      srcsmtp,
            "dstsmtp":      dstsmtp,
            "display_name": str(row.get("DN",    "") or "").strip(),
            "alias":        str(row.get("alias", "") or "").strip(),
            "storage_gb":   float(row.get("storage", 0) or 0),
            # normalised keys for matching
            "srcupn_key":   srcupn.lower(),
            "srcsmtp_key":  srcsmtp.lower(),
            "src_local":    srcupn.lower().split("@")[0],
            "dst_staging":  is_staging(dstsmtp),
        })

    print(f"  {len(records)} entries loaded ({sum(1 for r in records if r['platform']=='ShareGate')} ShareGate, "
          f"{sum(1 for r in records if r['platform']=='BitTitan')} BitTitan)")
    return records


# ═══════════════════════════════════════════════
# Load all Sharegate ZIPs
# ═══════════════════════════════════════════════

def process_zip(zip_path):
    try:
        zf = zipfile.ZipFile(zip_path, "r")
    except zipfile.BadZipFile:
        print(f"  [SKIP] Bad ZIP: {zip_path.name}"); return None

    sf = find_in_zip(zf, "0_summary")
    if not sf:
        print(f"  [SKIP] No summary: {zip_path.name}"); zf.close(); return None

    df = read_csv_zip(zf, sf)
    zf.close()
    if df is None or df.empty: return None

    meta = df[df["User name"].str.strip().str.lower() == "mailbox copy"]
    copy_opts   = {}
    meta_detail = ""
    meta_detail = ""
    if not meta.empty:
        copy_opts   = parse_copy_options(str(meta.iloc[0].get("Copy options", "")))
        meta_detail = str(meta.iloc[0].get("Details", ""))

    ml   = mail_range_label(copy_opts)
    sbkt = scope_bucket(ml)
    server = extract_server(zip_path.name)

    mailbox_rows = df[
        df["User name"].notna() &
        (~df["User name"].str.strip().str.lower().isin(["mailbox copy", ""]))
    ]

    results = []
    for _, row in mailbox_rows.iterrows():
        started = str(row.get("Started", "")).strip()
        ended   = str(row.get("Ended",   "")).strip()
        dest    = str(row.get("Destination email address", "")).strip()
        status  = determine_status(row, meta_detail)

        results.append({
            "zip_file":     zip_path.name,
            "zip_sort_key": extract_sort_key(zip_path.name),
            "server":       server,
            "user_name":    str(row.get("User name", "")).strip(),
            # FIX C: strip "Disabled_" prefix before storing
            "source_email": re.sub(r"(?i)^disabled_", "",
                                str(row.get("Email address", "")).strip()).lower(),
            "dest_email":   dest,
            "dest_staging": is_staging(dest),
            # FIX D: flag when source and destination local-parts differ
            "addr_mismatch": (
                re.sub(r"(?i)^disabled_", "",
                       str(row.get("Email address", "")).strip()).lower().split("@")[0]
                != dest.lower().split("@")[0]
            ),
            "status":       status,
            "successes":    int(row.get("Successes", 0) or 0),
            "warnings":     int(row.get("Warnings",  0) or 0),
            "errors":       int(row.get("Errors",    0) or 0),
            "started":      started,
            "started_dt":   parse_dt(started),
            "ended":        ended if ended.strip() not in ("", " ") else "",
            "mail_label":   ml,
            "scope_disp":   scope_display(ml),
            "scope_bucket": sbkt,
        })
        # FIX 5+E: "Incomplete" rows often carry artefact counts (≤15)
        # from Sharegate's account-check phase. Zero them only when the
        # count is small enough to be an artefact, not a partial migration.
        last = results[-1]
        if last["status"] == "Cancelled" and "incomplete" in last["raw_status"].lower():
            if last["successes"] <= 15:   # artefact threshold
                last["successes"] = 0
                last["warnings"]  = 0
                last["errors"]    = 0
            # else: real partial data — preserve it

    return results


def load_sharegate_logs(folder):
    zip_files = sorted(Path(folder).rglob("*.zip"))
    if not zip_files:
        print(f"No ZIP files in: {folder}"); return []
    print(f"Found {len(zip_files)} ZIP file(s) (searched subfolders)\n")
    all_records = []
    for zp in zip_files:
        print(f"  Reading: {zp.name}")
        result = process_zip(zp)
        if result:
            all_records.extend(result)
    return all_records


def deduplicate(records):
    groups = {}
    for r in records:
        groups.setdefault(r["source_email"], []).append(r)
    latest, superseded = [], []
    for email, runs in groups.items():
        if len(runs) == 1:
            latest.append(runs[0]); continue
        sorted_runs = sorted(runs,
                             key=lambda r: (
                                 r["started_dt"] or datetime.min,
                                 r["zip_sort_key"],
                                 -_STATUS_PRIORITY.get(r.get("status","Unknown"),99),
                                 r["zip_file"]),
                             reverse=True)
        # Attach run_count and all_runs to the latest record
        sorted_runs[0]["run_count"] = len(runs)
        sorted_runs[0]["all_runs"]  = sorted_runs  # newest first
        latest.append(sorted_runs[0])
        superseded.extend(sorted_runs[1:])
    for r in latest:
        r.setdefault("run_count", 1)
        r.setdefault("all_runs",  [r])
    return latest, superseded


# ═══════════════════════════════════════════════
# Matching engine
# ═══════════════════════════════════════════════

def build_sg_index(sg_latest):
    """Build lookup dicts for O(1) matching."""
    by_exact   = {}   # lower source_email → record
    by_local   = defaultdict(list)  # local-part → [records]
    for r in sg_latest:
        by_exact[r["source_email"]] = r
        local = r["source_email"].split("@")[0]
        by_local[local].append(r)
    return by_exact, by_local


def match_record(list_row, by_exact, by_local):
    """
    Returns (sg_record_or_None, match_type)
    match_type: 'exact_srcupn' | 'exact_srcsmtp' | 'fuzzy_local' | 'no_match'
    """
    # 1. Exact srcupn
    if list_row["srcupn_key"] in by_exact:
        return by_exact[list_row["srcupn_key"]], "exact_srcupn"
    # 2. Exact srcsmtp
    if list_row["srcsmtp_key"] and list_row["srcsmtp_key"] in by_exact:
        return by_exact[list_row["srcsmtp_key"]], "exact_srcsmtp"
    # 3. Local-part fuzzy (only if exactly one SG record shares the local part)
    local = list_row["src_local"]
    candidates = by_local.get(local, [])
    if len(candidates) == 1:
        return candidates[0], "fuzzy_local"
    return None, "no_match"


def run_comparison(master_list, sg_latest):
    by_exact, by_local = build_sg_index(sg_latest)

    # Track which SG records were matched (to find SG-only later)
    matched_sg_keys = set()

    matched      = []   # in list AND in SG logs
    not_started  = []   # in list, NOT in SG logs
    duplicates_in_list = defaultdict(list)  # srcupn_key → list rows

    # Detect intra-list duplicates first
    seen_keys = defaultdict(list)
    for row in master_list:
        seen_keys[row["srcupn_key"]].append(row)

    for list_row in master_list:
        sg_rec, match_type = match_record(list_row, by_exact, by_local)
        dup_flag = len(seen_keys[list_row["srcupn_key"]]) > 1

        if sg_rec:
            matched_sg_keys.add(sg_rec["source_email"])
            matched.append({
                "list":       list_row,
                "sg":         sg_rec,
                "match_type": match_type,
                "is_dup_in_list": dup_flag,
            })
        else:
            not_started.append({
                "list":           list_row,
                "is_dup_in_list": dup_flag,
            })

    # SG records that didn't match anything in the list
    sg_only = [r for r in sg_latest if r["source_email"] not in matched_sg_keys]

    return matched, not_started, sg_only


# ═══════════════════════════════════════════════
# openpyxl style helpers
# ═══════════════════════════════════════════════

def hfill(hex_color):
    return PatternFill("solid", start_color=hex_color, end_color=hex_color)

def tborder():
    s = Side(style="thin", color=C["border"])
    return Border(left=s, right=s, top=s, bottom=s)

def hdr_row(ws, row, cols, bg=C["hdr_bg"], fg=C["hdr_fg"]):
    for c, label in enumerate(cols, 1):
        cell = ws.cell(row=row, column=c, value=label)
        cell.font      = Font(name="Arial", bold=True, color=fg, size=10)
        cell.fill      = hfill(bg)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = tborder()
    ws.row_dimensions[row].height = 22

def data_cell(ws, row, col, value, bg=None, fg="1F2937",
              bold=False, wrap=False, align="left", fmt=None):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font      = Font(name="Arial", color=fg, bold=bold, size=9)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    cell.border    = tborder()
    if bg:   cell.fill          = hfill(bg)
    if fmt:  cell.number_format = fmt
    return cell

def title_row(ws, text, subtitle="", ncols=18):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(row=1, column=1, value=text)
    c.font      = Font(name="Arial", bold=True, size=14, color=C["hdr_fg"])
    c.fill      = hfill(C["hdr_bg"])
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 32
    if subtitle:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
        s = ws.cell(row=2, column=1, value=subtitle)
        s.font      = Font(name="Arial", italic=True, size=9, color="6B7280")
        s.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[2].height = 16

def sec_hdr(ws, row, text, ncols=18):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=f"  {text}")
    c.font      = Font(name="Arial", bold=True, size=11, color=C["sec_fg"])
    c.fill      = hfill(C["sec_bg"])
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 22

def freeze_filter(ws, freeze_row, max_col):
    ws.freeze_panes = ws.cell(row=freeze_row, column=1)
    ws.auto_filter.ref = f"A{freeze_row-1}:{get_column_letter(max_col)}{freeze_row-1}"

def row_alt(idx, bg_a=C["white"], bg_b=C["alt"]):
    return bg_a if idx % 2 == 0 else bg_b


# ═══════════════════════════════════════════════
# Column layouts
# ═══════════════════════════════════════════════

MATCHED_COLS = [
    # Master list fields
    "Platform", "Source Email (List)", "Src SMTP (List)",
    "Dest SMTP (List)", "Display Name", "Alias", "Storage (GB)",
    "Dest Type (List)",
    # Match info
    "Match Type",
    # Sharegate fields
    "SG Status", "SG Scope", "SG Mail Range",
    "SG Server", "SG Dest Email", "SG Dest Type",
    "SG Successes", "SG Warnings", "SG Errors",
    "SG Started", "SG Ended",
    "Run Count", "Duplicate in List?",
]

NOT_STARTED_COLS = [
    "Platform", "Source Email (List)", "Src SMTP (List)",
    "Dest SMTP (List)", "Display Name", "Alias", "Storage (GB)",
    "Dest Type (List)", "Duplicate in List?",
]

SG_ONLY_COLS = [
    "SG Source Email", "SG User Name", "SG Status",
    "SG Scope", "SG Mail Range", "SG Server",
    "SG Dest Email", "SG Dest Type",
    "SG Successes", "SG Warnings", "SG Errors",
    "SG Started", "SG Ended", "Run Count", "ZIP File",
]

REMIG_COLS = [
    "Source Email", "Run #", "Run Role", "Status",
    "Scope", "Mail Range", "Server",
    "Dest Email", "Dest Type",
    "Successes", "Warnings", "Errors",
    "Started", "Ended",
    "Journey (what changed vs previous run)",
]


def write_matched_row(ws, row_num, m, idx):
    lr   = m["list"]
    sg   = m["sg"]
    mt   = m["match_type"]
    dup  = m["is_dup_in_list"]

    status_bg, status_fg = STATUS_BG.get(sg["status"], ("F1F5F9", "475569"))
    scope_bg,  scope_fg  = SCOPE_BG.get(sg["scope_bucket"], ("F1F5F9", "6B7280"))
    base_bg = C["staging"] if lr["dst_staging"] else row_alt(idx)
    base_fg = C["staging_dk"] if lr["dst_staging"] else "1F2937"
    fuzzy_bg = C["fuzzy"] if mt == "fuzzy_local" else None

    vals = [
        lr["platform"],
        lr["srcupn"],
        lr["srcsmtp"],
        lr["dstsmtp"],
        lr["display_name"],
        lr["alias"],
        round(lr["storage_gb"], 4) if lr["storage_gb"] else None,
        "Staging" if lr["dst_staging"] else "Production",
        {"exact_srcupn": "Exact (srcupn)", "exact_srcsmtp": "Exact (srcsmtp)",
         "fuzzy_local": "⚠ Fuzzy (local-part)"}.get(mt, mt),
        sg["status"],
        sg["scope_disp"],
        sg["mail_label"],
        sg["server"],
        sg["dest_email"],
        "Staging" if sg["dest_staging"] else "Production",
        sg["successes"],
        sg["warnings"],
        sg["errors"],
        sg["started"],
        sg["ended"],
        sg["run_count"],
        "Yes ⚠" if dup else "No",
    ]

    for col, val in enumerate(vals, 1):
        bg = base_bg
        fg = base_fg
        if col == 9  and mt == "fuzzy_local": bg, fg = C["fuzzy"], C["fuzzy_dk"]
        elif col == 10: bg, fg = status_bg, status_fg
        elif col == 11: bg, fg = scope_bg, scope_fg
        elif col == 22 and dup: bg, fg = C["partial"], C["partial_dk"]

        num_align = "right" if isinstance(val, (int, float)) else "left"
        fmt = "#,##0" if isinstance(val, int) else ("0.0000" if col == 7 else None)
        data_cell(ws, row_num, col, val, bg=bg, fg=fg,
                  align=num_align, fmt=fmt)
    ws.row_dimensions[row_num].height = 15


def write_not_started_row(ws, row_num, ns, idx):
    lr  = ns["list"]
    dup = ns["is_dup_in_list"]
    bg  = C["staging"] if lr["dst_staging"] else row_alt(idx)
    fg  = C["staging_dk"] if lr["dst_staging"] else "1F2937"

    vals = [
        lr["platform"], lr["srcupn"], lr["srcsmtp"], lr["dstsmtp"],
        lr["display_name"], lr["alias"],
        round(lr["storage_gb"], 4) if lr["storage_gb"] else None,
        "Staging" if lr["dst_staging"] else "Production",
        "Yes ⚠" if dup else "No",
    ]
    for col, val in enumerate(vals, 1):
        cell_bg = bg
        cell_fg = fg
        if col == 9 and dup: cell_bg, cell_fg = C["partial"], C["partial_dk"]
        fmt = "#,##0" if isinstance(val, int) else ("0.0000" if col == 7 else None)
        data_cell(ws, row_num, col, val, bg=cell_bg, fg=cell_fg,
                  align="right" if isinstance(val, (int, float)) else "left", fmt=fmt)
    ws.row_dimensions[row_num].height = 15


def write_sg_only_row(ws, row_num, r, idx):
    bg_a, fg_a = STATUS_BG.get(r["status"], ("F1F5F9", "475569"))
    sc_b, fg_b = SCOPE_BG.get(r["scope_bucket"], ("F1F5F9", "6B7280"))
    base = C["staging"] if r["dest_staging"] else row_alt(idx)

    vals = [
        r["source_email"], r["user_name"], r["status"],
        r["scope_disp"], r["mail_label"], r["server"],
        r["dest_email"], "Staging" if r["dest_staging"] else "Production",
        r["successes"], r["warnings"], r["errors"],
        r["started"], r["ended"], r["run_count"], r["zip_file"],
    ]
    for col, val in enumerate(vals, 1):
        bg = base
        fg = "1F2937"
        if col == 3: bg, fg = bg_a, fg_a
        elif col == 4: bg, fg = sc_b, fg_b
        fmt = "#,##0" if isinstance(val, int) else None
        data_cell(ws, row_num, col, val, bg=bg, fg=fg,
                  align="right" if isinstance(val, int) else "left", fmt=fmt)
    ws.row_dimensions[row_num].height = 15


def describe_transition(prev, curr):
    parts = []
    if prev["status"] in ("Cancelled", "Failed") and curr["status"] not in ("Cancelled", "Failed"):
        parts.append(f"Restarted after {prev['status']}")
    elif prev["status"] != curr["status"]:
        parts.append(f"{prev['status']} → {curr['status']}")
    if prev["scope_bucket"] != curr["scope_bucket"]:
        parts.append(f"Scope: {prev['scope_disp']} → {curr['scope_disp']}")
    elif prev["scope_bucket"] == curr["scope_bucket"] == "date-bounded":
        if prev["mail_label"] != curr["mail_label"]:
            parts.append(f"Range updated: {prev['scope_disp']} → {curr['scope_disp']}")
    if prev["server"] != curr["server"]:
        parts.append(f"Server: {prev['server']} → {curr['server']}")
    if prev["dest_staging"] != curr["dest_staging"]:
        parts.append("Dest: " + ("prod→staging" if curr["dest_staging"] else "staging→prod"))
    return " | ".join(parts) if parts else "Re-run (no scope/status change)"


# ═══════════════════════════════════════════════
# Sheet builders
# ═══════════════════════════════════════════════

def build_summary_sheet(wb, matched, not_started, sg_only, all_sg, master_list, generated):
    ws = wb.active
    ws.title = "📊 Summary"
    ws.sheet_view.showGridLines = False
    total_list = len(master_list)
    total_sg   = len(all_sg)

    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value     = "Sharegate Migration Comparison Report"
    c.font      = Font(name="Arial", size=16, bold=True, color=C["hdr_fg"])
    c.fill      = hfill(C["hdr_bg"])
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 38

    ws.merge_cells("A2:F2")
    s = ws["A2"]
    s.value     = (f"Generated: {generated}   |   Master list: {total_list} entries   |   "
                   f"Sharegate logs: {total_sg} unique mailboxes")
    s.font      = Font(name="Arial", size=9, italic=True, color="6B7280")
    s.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 16

    def kv_row(ws, row, label, val, pct_of=None, bg=C["white"], fg="1F2937", bold_v=False):
        lc = ws.cell(row=row, column=1, value=label)
        lc.font      = Font(name="Arial", size=10, bold=True, color=fg)
        lc.fill      = hfill(bg)
        lc.alignment = Alignment(horizontal="right", vertical="center")
        lc.border    = tborder()
        vc = ws.cell(row=row, column=2, value=val)
        vc.font      = Font(name="Arial", size=10, bold=bold_v, color=fg)
        vc.fill      = hfill(bg)
        vc.alignment = Alignment(horizontal="left", vertical="center")
        vc.border    = tborder()
        if pct_of and pct_of > 0:
            pc = ws.cell(row=row, column=3, value=val/pct_of)
            pc.font           = Font(name="Arial", size=10, color=fg)
            pc.fill           = hfill(bg)
            pc.alignment      = Alignment(horizontal="left", vertical="center")
            pc.border         = tborder()
            pc.number_format  = "0.0%"
        ws.row_dimensions[row].height = 16

    row = 4
    sec_hdr(ws, row, "MASTER LIST  vs  SHAREGATE LOGS", ncols=6); row += 1
    kv_row(ws, row, "Total mailboxes in master list",   total_list,         bg=C["white"]); row += 1
    kv_row(ws, row, "Unique mailboxes in SG logs",      total_sg,           bg=C["white"]); row += 1
    kv_row(ws, row, "✅  Matched (found in SG logs)",   len(matched),       pct_of=total_list, bg=C["matched"],   fg=C["matched_dk"], bold_v=True); row += 1
    kv_row(ws, row, "⏳  Not yet started (no SG log)",  len(not_started),   pct_of=total_list, bg=C["pending"],   fg=C["pending_dk"]); row += 1
    kv_row(ws, row, "❓  In SG logs but not in list",   len(sg_only),       pct_of=total_sg,   bg=C["sg_only"],   fg=C["sg_only_dk"]); row += 1

    row += 1
    sec_hdr(ws, row, "MATCHED MAILBOXES — STATUS BREAKDOWN", ncols=6); row += 1
    status_cnt = Counter(m["sg"]["status"] for m in matched)
    for status in ["Completed", "In Progress", "Cancelled", "Failed", "Partial", "Unknown"]:
        cnt = status_cnt.get(status, 0)
        if cnt == 0: continue
        bg, fg = STATUS_BG.get(status, (C["white"], "1F2937"))
        kv_row(ws, row, status, cnt, pct_of=len(matched), bg=bg, fg=fg); row += 1

    row += 1
    sec_hdr(ws, row, "MATCHED MAILBOXES — SCOPE BREAKDOWN  (latest run per mailbox)", ncols=6); row += 1
    scope_cnt = Counter(m["sg"]["scope_bucket"] for m in matched)
    label_cnt = Counter(m["sg"]["scope_disp"]   for m in matched)
    for bkt, display in [("full","Full History"),("date-bounded","Date-Bounded"),
                          ("no-mail","Mail Not Copied"),("unknown","Unknown")]:
        cnt = scope_cnt.get(bkt, 0)
        if cnt == 0: continue
        bg, fg = SCOPE_BG.get(bkt, (C["white"], "1F2937"))
        kv_row(ws, row, display, cnt, pct_of=len(matched), bg=bg, fg=fg, bold_v=True); row += 1
        for lbl, lc in label_cnt.most_common():
            if scope_bucket(lbl) == bkt and lbl != display:
                ws.cell(row=row, column=1, value=f"    {lbl}").font = Font(name="Arial", size=9, italic=True, color="6B7280")
                ws.cell(row=row, column=1).fill = hfill(bg)
                ws.cell(row=row, column=1).alignment = Alignment(horizontal="right", vertical="center")
                ws.cell(row=row, column=2, value=lc).font = Font(name="Arial", size=9, color="6B7280")
                ws.cell(row=row, column=2).fill = hfill(bg)
                ws.cell(row=row, column=2).alignment = Alignment(horizontal="left")
                ws.row_dimensions[row].height = 14; row += 1

    row += 1
    sec_hdr(ws, row, "MATCHED MAILBOXES — DESTINATION TYPE", ncols=6); row += 1
    n_stag = sum(1 for m in matched if m["list"]["dst_staging"])
    n_prod = len(matched) - n_stag
    kv_row(ws, row, "Production", n_prod, pct_of=len(matched), bg=C["matched"],  fg=C["matched_dk"]); row += 1
    if n_stag:
        kv_row(ws, row, "Staging", n_stag, pct_of=len(matched), bg=C["staging"], fg=C["staging_dk"]); row += 1

    row += 1
    sec_hdr(ws, row, "MATCH QUALITY", ncols=6); row += 1
    mt_cnt = Counter(m["match_type"] for m in matched)
    for mt, label in [("exact_srcupn","Exact match on srcupn"),
                      ("exact_srcsmtp","Exact match on srcsmtp"),
                      ("fuzzy_local","⚠ Fuzzy match (local-part only)")]:
        cnt = mt_cnt.get(mt, 0)
        if cnt == 0: continue
        bg = C["fuzzy"] if mt == "fuzzy_local" else C["white"]
        fg = C["fuzzy_dk"] if mt == "fuzzy_local" else "1F2937"
        kv_row(ws, row, label, cnt, pct_of=len(matched), bg=bg, fg=fg); row += 1

    row += 1
    sec_hdr(ws, row, "RE-MIGRATIONS", ncols=6); row += 1
    remig_in_matched = sum(1 for m in matched if m["sg"]["run_count"] > 1)
    kv_row(ws, row, "Matched mailboxes run >1 time", remig_in_matched,
           pct_of=len(matched), bg=C["remig"], fg=C["remig_dk"]); row += 1

    row += 1
    sec_hdr(ws, row, "NOT YET STARTED — PLATFORM BREAKDOWN", ncols=6); row += 1
    plat_cnt = Counter(ns["list"]["platform"] for ns in not_started)
    for plat, cnt in plat_cnt.most_common():
        kv_row(ws, row, plat, cnt, pct_of=len(not_started)); row += 1

    set_col_widths_dict(ws, {"A": 38, "B": 12, "C": 10})
    ws.sheet_view.showGridLines = False


def build_matched_sheet(wb, matched, generated):
    ws = wb.create_sheet("✅ Matched")
    title_row(ws, "✅ Matched — Found in Sharegate Logs",
              subtitle=(f"Generated: {generated}   |   {len(matched)} mailbox(es) matched   |   "
                        "Green = Full History · Yellow = Date-Bounded · Purple = Staging destination   |   "
                        "⚠ Fuzzy rows: matched on local-part only — verify manually"),
              ncols=len(MATCHED_COLS))
    hdr_row(ws, 3, MATCHED_COLS)
    for idx, m in enumerate(sorted(matched, key=lambda x: x["list"]["srcupn"].lower())):
        write_matched_row(ws, 4 + idx, m, idx)
    freeze_filter(ws, 4, len(MATCHED_COLS))
    set_col_widths_dict(ws, {
        "A": 12, "B": 34, "C": 34, "D": 38, "E": 22, "F": 22, "G": 12,
        "H": 14, "I": 22, "J": 14, "K": 18, "L": 38, "M": 12, "N": 34,
        "O": 14, "P": 11, "Q": 11, "R": 11, "S": 22, "T": 22, "U": 10, "V": 16,
    })


def build_not_started_sheet(wb, not_started, generated):
    ws = wb.create_sheet("⏳ Not Yet Started")
    title_row(ws, "⏳ Not Yet Started — No Sharegate Log Found",
              subtitle=(f"Generated: {generated}   |   {len(not_started)} mailbox(es)   |   "
                        "These appear in the master list but have no matching Sharegate ZIP log"),
              ncols=len(NOT_STARTED_COLS))
    hdr_row(ws, 3, NOT_STARTED_COLS)
    for idx, ns in enumerate(sorted(not_started, key=lambda x: x["list"]["srcupn"].lower())):
        write_not_started_row(ws, 4 + idx, ns, idx)
    freeze_filter(ws, 4, len(NOT_STARTED_COLS))
    set_col_widths_dict(ws, {
        "A": 12, "B": 34, "C": 34, "D": 38, "E": 22, "F": 22, "G": 12, "H": 14, "I": 16,
    })


def build_sg_only_sheet(wb, sg_only, generated):
    ws = wb.create_sheet("❓ SG Only")
    title_row(ws, "❓ Sharegate Only — Not Found in Master List",
              subtitle=(f"Generated: {generated}   |   {len(sg_only)} mailbox(es)   |   "
                        "These appeared in Sharegate logs but were not matched to any entry in the master list"),
              ncols=len(SG_ONLY_COLS))
    hdr_row(ws, 3, SG_ONLY_COLS)
    for idx, r in enumerate(sorted(sg_only, key=lambda r: r["source_email"])):
        write_sg_only_row(ws, 4 + idx, r, idx)
    freeze_filter(ws, 4, len(SG_ONLY_COLS))
    set_col_widths_dict(ws, {
        "A": 34, "B": 18, "C": 14, "D": 18, "E": 38, "F": 12,
        "G": 34, "H": 14, "I": 11, "J": 11, "K": 11,
        "L": 22, "M": 22, "N": 10, "O": 38,
    })


def build_remig_sheet(wb, all_sg_raw):
    """All runs for mailboxes that appeared in >1 ZIP."""
    ws = wb.create_sheet("🔁 Re-migration Log")

    groups = defaultdict(list)
    for r in all_sg_raw:
        groups[r["source_email"]].append(r)
    multi = {k: sorted(v, key=lambda r: (r["started_dt"] or datetime.min, r["zip_sort_key"]))
             for k, v in groups.items() if len(v) > 1}

    title_row(ws,
              f"🔁 Re-migration Log — {len(multi)} mailbox(es) with multiple runs",
              subtitle=("Chronological run history for every mailbox that appeared in more than one ZIP. "
                        "Journey column explains what changed between runs."),
              ncols=len(REMIG_COLS))
    hdr_row(ws, 3, REMIG_COLS)

    data_row = 4
    for email, runs in sorted(multi.items()):
        n = len(runs)
        for i, run in enumerate(runs):
            is_latest = (i == n - 1)
            bg_b, fg_b = STATUS_BG.get(run["status"], ("F1F5F9", "475569"))
            sc_b, fg_s = SCOPE_BG.get(run["scope_bucket"], ("F1F5F9", "6B7280"))
            base_bg = bg_b if is_latest else C["remig"]
            base_fg = fg_b if is_latest else C["remig_dk"]

            journey = ("(first run)"
                       if i == 0 else describe_transition(runs[i-1], run))
            if is_latest and i > 0:
                journey = f"✅ LATEST  |  {journey}"
            elif is_latest:
                journey = "✅ LATEST (only run stored)"

            vals = [
                run["source_email"], i+1,
                "Latest" if is_latest else f"Run {i+1} of {n}",
                run["status"], run["scope_disp"], run["mail_label"], run["server"],
                run["dest_email"], "Staging" if run["dest_staging"] else "Production",
                run["successes"], run["warnings"], run["errors"],
                run["started"], run["ended"], journey,
            ]
            for col, val in enumerate(vals, 1):
                bg, fg = base_bg, base_fg
                if col == 4:  bg, fg = bg_b,  fg_b
                elif col == 5: bg, fg = sc_b,  fg_s
                elif col == 15:
                    bg = "FFFBEB" if not is_latest else C["matched"]
                    fg = "92400E" if not is_latest else C["matched_dk"]
                data_cell(ws, data_row, col, val, bg=bg, fg=fg,
                          align="right" if isinstance(val, int) else "left",
                          wrap=(col == 15),
                          fmt="#,##0" if isinstance(val, int) else None)
            ws.row_dimensions[data_row].height = 18
            data_row += 1

        # grey spacer
        for col in range(1, len(REMIG_COLS)+1):
            ws.cell(row=data_row, column=col).fill = hfill("E2E8F0")
        ws.row_dimensions[data_row].height = 5
        data_row += 1

    ws.freeze_panes = ws.cell(row=4, column=1)
    ws.auto_filter.ref = f"A3:{get_column_letter(len(REMIG_COLS))}3"
    set_col_widths_dict(ws, {
        "A": 34, "B":  7, "C": 14, "D": 14, "E": 18,
        "F": 38, "G": 12, "H": 34, "I": 14,
        "J": 11, "K": 11, "L": 11, "M": 22, "N": 22, "O": 55,
    })


def set_col_widths_dict(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


# ═══════════════════════════════════════════════
# Main
# ═══════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(description="Sharegate Migration Comparison Tool")
    parser.add_argument("--list",   default="Shared_Mailboxes-OneList.xlsx",
                        help="Path to master mailbox list Excel file")
    parser.add_argument("--folder", default=".",
                        help="Folder containing Sharegate ZIP log files")
    parser.add_argument(
        "--overrides", default=None,
        help="Path to manual live-state Excel (ShareGate-Copying_and_Not_Started.xlsx). "
             "Overrides ZIP-derived status for Copying and Not Started mailboxes."
    )
    parser.add_argument("--output", default="comparison_report.xlsx",
                        help="Output Excel filename")
    args = parser.parse_args()

    if not Path(args.list).exists():
        print(f"ERROR: Master list not found: {args.list}"); sys.exit(1)
    if not Path(args.folder).exists():
        print(f"ERROR: Folder not found: {args.folder}"); sys.exit(1)

    # ── 1. Load data ──
    master_list = load_master_list(args.list)
    all_sg_raw  = load_sharegate_logs(args.folder)
    if not all_sg_raw:
        print("No Sharegate data found."); sys.exit(1)

    print(f"\n📦 Raw SG records: {len(all_sg_raw)}")
    sg_latest, sg_superseded = deduplicate(all_sg_raw)
    print(f"📊 Unique SG mailboxes (latest run): {len(sg_latest)}")

    # ── 2. Compare ──
    matched, not_started, sg_only = run_comparison(master_list, sg_latest)

    print(f"\n{'─'*52}")
    print(f"  Master list entries         : {len(master_list):>6}")
    print(f"  Unique SG mailboxes         : {len(sg_latest):>6}")
    print(f"  ✅  Matched                  : {len(matched):>6}  ({len(matched)/len(master_list)*100:.1f}% of list)")
    print(f"  ⏳  Not yet started          : {len(not_started):>6}  ({len(not_started)/len(master_list)*100:.1f}% of list)")
    print(f"  ❓  SG logs not in list      : {len(sg_only):>6}")
    sc = Counter(m["sg"]["status"] for m in matched)
    print(f"\n  Status of matched mailboxes:")
    for k, v in sc.most_common():
        print(f"    {k:<20}: {v:>5}")
    sp = Counter(m["sg"]["scope_bucket"] for m in matched)
    print(f"\n  Scope of matched mailboxes:")
    for k, v in sp.most_common():
        print(f"    {k:<20}: {v:>5}")
    print(f"{'─'*52}")

    # ── 3. Build workbook ──
    generated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    wb = Workbook()
    build_summary_sheet(wb, matched, not_started, sg_only, sg_latest, master_list, generated)
    build_matched_sheet(wb, matched, generated)
    build_not_started_sheet(wb, not_started, generated)
    build_sg_only_sheet(wb, sg_only, generated)
    build_remig_sheet(wb, all_sg_raw)

    output_path = Path(args.output)
    wb.save(output_path)
    print(f"\n✅  Report saved: {output_path}")
    print(f"   Sheets: {', '.join(wb.sheetnames)}")


if __name__ == "__main__":
    main()