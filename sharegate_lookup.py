#!/usr/bin/env python3
"""
Sharegate Mailbox Lookup Tool
==============================
Cross-references a list of destination email addresses against all Sharegate
migration ZIP logs and produces a colour-coded Excel report showing:

  Sheet 1 – 📊 Summary        : Counts — Found+Completed, Found+Cancelled, Not Found
  Sheet 2 – ✅🚫 Found        : Every matched address with its migration status,
                                 source email, successes, server, scope, and notes
  Sheet 3 – ⏳ NOT in Sharegate: Addresses that had no matching Sharegate log record

INPUT — two modes:
  1. Text file  (--list emails.txt)
     One destination email address per line.
     Blank lines and lines starting with # are ignored.

  2. Excel file (--list addresses.xlsx)
     Reads the first column of the first sheet.
     If the first row looks like a header it is skipped automatically.

The lookup matches on DESTINATION email address (case-insensitive).
It uses the deduplicated "latest run per mailbox" data — the same logic
as the dashboard and Excel report scripts.

Usage:
    python sharegate_lookup.py --list emails.txt     --folder C:/MigrationLogs
    python sharegate_lookup.py --list addresses.xlsx --folder C:/MigrationLogs
    python sharegate_lookup.py --list emails.txt     --folder C:/MigrationLogs --output my_lookup.xlsx

Requirements:
    pip install pandas openpyxl
"""

import argparse
import re
import sys
import zipfile
from collections import defaultdict
from io import StringIO
from pathlib import Path
from datetime import datetime
try:
    from override_module import load_overrides, apply_overrides
except ImportError:
    def load_overrides(p): return {}
    def apply_overrides(r, o): return r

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


# ═══════════════════════════════════════════════════════════════
# Colour palette
# ═══════════════════════════════════════════════════════════════
C = {
    "hdr_bg":       "1F2937",
    "hdr_fg":       "F9FAFB",
    "sec_bg":       "374151",
    "sec_fg":       "E5E7EB",
    "completed":    "D1FAE5",
    "completed_dk": "065F46",
    "cancelled":    "FEE2E2",
    "cancelled_dk": "991B1B",
    "partial":      "FEF3C7",
    "partial_dk":   "92400E",
    "inprog":       "DBEAFE",
    "inprog_dk":    "1E40AF",
    "not_found":    "FEF9C3",
    "not_found_dk": "78350F",
    "alias":        "FFF7ED",
    "alias_dk":     "C2410C",
    "white":        "FFFFFF",
    "alt":          "F8FAFC",
    "border":       "CBD5E1",
    "unknown":      "F1F5F9",
    "unknown_dk":   "475569",
}

STATUS_COLORS = {
    "Completed":   (C["completed"],  C["completed_dk"]),
    "Cancelled":   (C["cancelled"],  C["cancelled_dk"]),
    "Failed":      (C["cancelled"],  C["cancelled_dk"]),
    "Partial":     (C["partial"],    C["partial_dk"]),
    "In Progress": (C["inprog"],     C["inprog_dk"]),
    "Copying":     (C["inprog"],     C["inprog_dk"]),
    "Unknown":     (C["unknown"],    C["unknown_dk"]),
    "Not Started": ("F0F9FF",          "0369A1"),   # light sky blue
    "Copying":     (C["inprog"],     C["inprog_dk"]),
}


# ═══════════════════════════════════════════════════════════════
# Sharegate parsing helpers  (mirrors the other scripts)
# ═══════════════════════════════════════════════════════════════

# Status priority for dedup tiebreaking (lower = better = kept when timestamps tie)
_STATUS_PRIORITY = {
    "Completed":   0,
    "Partial":     1,
    "In Progress": 2,
    "Cancelled":   3,
    "Failed":      3,
    "Unknown":     4,
}


def parse_copy_options(text):
    if not isinstance(text, str) or not text.strip():
        return {}
    clean = text.replace('\t', '\n')
    patterns = {
        "copy_mail":         r"Copy mail[:\s]+(True|False)",
        "mail_range_start":  r"Mail time range start[:\s]+([^\n]+)",
        "mail_range_end":    r"Mail time range end[:\s]+([^\n]+)",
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
    for fmt in ("%Y-%m-%dT%H:%M:%SZ", "%Y-%m-%dT%H:%M:%S",
                "%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%m-%d-%Y"):
        try:
            days = (datetime.now() - datetime.strptime(start, fmt)).days
            days_str = f" (~{days:,} days)"
            break
        except ValueError:
            continue
    return (f"From {start} → Today{days_str}"
            if end.lower() in ("today", "now", "") else f"Date range: {start} → {end}")


def scope_display(label):
    if label == "Full history (all mail)": return "Full History"
    if label == "Not available":           return "Unknown"
    m = re.search(r'~([\d,]+)\s*days', label)
    if m: return f"Date-Bounded ({m.group(1)} days)"
    if "date-bounded" in label.lower() or "from " in label.lower(): return "Date-Bounded"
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
    name = re.sub(r"(?i)^(SERVER)_([0-9])", r"\1\2", name)    # underscore
    name = re.sub(r"(?i)^(SERVER)\s+([0-9])", r"\1\2", name)  # space
    return name


def extract_server(zip_name):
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


# ═══════════════════════════════════════════════════════════════
# Load lookup list
# ═══════════════════════════════════════════════════════════════

def load_lookup_list(path):
    """
    Load destination email addresses from a text file or Excel file.
    Returns a list of original-case strings.
    """
    p = Path(path)
    if not p.exists():
        print(f"ERROR: Lookup file not found: {path}"); sys.exit(1)

    emails = []

    if p.suffix.lower() in (".xlsx", ".xls", ".xlsm"):
        df = pd.read_excel(p, header=None)
        # Auto-detect header row: skip first row if it doesn't look like an email
        start_row = 0
        first_val = str(df.iloc[0, 0]).strip()
        if "@" not in first_val:
            start_row = 1
        for val in df.iloc[start_row:, 0]:
            s = str(val).strip()
            if s and s.lower() != "nan" and "@" in s:
                emails.append(s)

    else:
        # Plain text — one email per line
        with open(p, encoding="utf-8", errors="replace") as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#") and "@" in line:
                    emails.append(line)

    # Deduplicate while preserving order
    seen = set()
    unique = []
    for e in emails:
        key = e.lower()
        if key not in seen:
            seen.add(key)
            unique.append(e)

    print(f"  Loaded {len(unique)} unique destination address(es) from {p.name}")
    return unique


# ═══════════════════════════════════════════════════════════════
# Load + deduplicate Sharegate ZIPs  (same logic as other scripts)
# ═══════════════════════════════════════════════════════════════

def process_zip(zip_path):
    try:
        zf = zipfile.ZipFile(zip_path, "r")
    except zipfile.BadZipFile:
        print(f"  [SKIP] Bad ZIP: {zip_path.name}"); return None

    sf = next((f for f in zf.namelist() if "summary" in f.lower()), None)
    if not sf:
        print(f"  [SKIP] No summary: {zip_path.name}"); zf.close(); return None

    try:
        with zf.open(sf) as f:
            df = pd.read_csv(StringIO(f.read().decode("utf-8-sig", errors="replace")),
                             low_memory=False)
    except Exception as e:
        print(f"  [SKIP] CSV error in {zip_path.name}: {e}"); zf.close(); return None
    finally:
        zf.close()

    if df is None or df.empty: return None

    meta = df[df["User name"].str.strip().str.lower() == "mailbox copy"]
    copy_opts, meta_detail = {}, ""
    if not meta.empty:
        copy_opts   = parse_copy_options(str(meta.iloc[0].get("Copy options", "")))
        meta_detail = str(meta.iloc[0].get("Details", ""))

    ml     = mail_range_label(copy_opts)
    server = extract_server(zip_path.name)

    mailbox_rows = df[
        df["User name"].notna() &
        (~df["User name"].str.strip().str.lower().isin(["mailbox copy", ""]))
    ]

    results = []
    for _, row in mailbox_rows.iterrows():
        started_str = str(row.get("Started", "")).strip()
        dest        = str(row.get("Destination email address", "")).strip()
        src_raw     = str(row.get("Email address", "")).strip()
        src_clean   = re.sub(r"(?i)^disabled_", "", src_raw).lower()
        status      = determine_status(row, meta_detail)
        succ        = int(row.get("Successes", 0) or 0)
        warn        = int(row.get("Warnings",  0) or 0)
        err         = int(row.get("Errors",    0) or 0)

        # FIX E: zero artefact successes on Incomplete rows
        raw_status = str(row.get("Status", "")).strip().lower()
        if status == "Cancelled" and "incomplete" in raw_status and succ <= 15:
            succ = warn = err = 0

        src_local = src_clean.split("@")[0]
        dst_local = dest.lower().split("@")[0]
        mismatch  = src_local != dst_local

        results.append({
            "zip_file":     zip_path.name,
            "zip_sort_key": extract_sort_key(zip_path.name),
            "server":       server,
            "source_email": src_clean,
            "source_raw":   src_raw,
            "dest_email":   dest,
            "dest_lower":   dest.lower(),
            "staging":      is_staging(dest),
            "status":       status,
            "raw_status":   raw_status,
            "successes":    succ,
            "warnings":     warn,
            "errors":       err,
            "started":      started_str,
            "started_dt":   parse_dt(started_str),
            "ended":        str(row.get("Ended", "")).strip(),
            "mail_label":   ml,
            "scope_disp":   scope_display(ml),
            "addr_mismatch": mismatch,
        })

    return results


def load_sharegate_logs(folder):
    zip_files = sorted(Path(folder).rglob("*.zip"))
    if not zip_files:
        print(f"No ZIP files found in {folder} (including subfolders). Check the path."); sys.exit(1)
    print(f"  Found {len(zip_files)} ZIP file(s) (searched subfolders)")
    all_records = []
    for zp in zip_files:
        result = process_zip(zp)
        if result:
            all_records.extend(result)
    return all_records


def deduplicate(all_records):
    groups = defaultdict(list)
    for r in all_records:
        # Key on dest_lower so lookup by destination works correctly
        groups[r["dest_lower"]].append(r)

    latest = {}
    for dest_key, runs in groups.items():
        if len(runs) == 1:
            latest[dest_key] = runs[0]
            continue
        sorted_runs = sorted(
            runs,
            key=lambda r: (
                r["started_dt"] or datetime.min,
                r["zip_sort_key"],
                -_STATUS_PRIORITY.get(r["status"], 99),
                r["zip_file"]
            ),
            reverse=True
        )
        latest[dest_key] = sorted_runs[0]

    return latest


# ═══════════════════════════════════════════════════════════════
# Matching
# ═══════════════════════════════════════════════════════════════

def run_lookup(lookup_list, latest_by_dest):
    matched   = []
    not_found = []

    for original_email in lookup_list:
        key = original_email.lower().strip()
        if key in latest_by_dest:
            rec = latest_by_dest[key]
            matched.append({
                "provided":      original_email,
                "source":        rec["source_raw"],
                "dest":          rec["dest_email"],
                "status":        rec["status"],
                "successes":     rec["successes"],
                "warnings":      rec["warnings"],
                "errors":        rec["errors"],
                "server":        rec["server"],
                "scope":         rec["scope_disp"],
                "mail_label":    rec["mail_label"],
                "staging":       rec["staging"],
                "alias_changed": rec["addr_mismatch"],
                "started":       rec["started"],
                "ended":         rec["ended"],
                "zip_file":      rec["zip_file"],
            })
        else:
            not_found.append(original_email)

    return matched, not_found


# ═══════════════════════════════════════════════════════════════
# Excel report builder
# ═══════════════════════════════════════════════════════════════

def hfill(c): return PatternFill("solid", start_color=c, end_color=c)

def thin_border():
    s = Side(style="thin", color=C["border"])
    return Border(left=s, right=s, top=s, bottom=s)

def write_cell(ws, r, c, v, bg=None, fg="1F2937", bold=False,
               align="left", wrap=False, fmt=None):
    cl = ws.cell(r, c, v)
    cl.font      = Font(name="Arial", color=fg, bold=bold, size=9)
    cl.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    cl.border    = thin_border()
    if bg:  cl.fill          = hfill(bg)
    if fmt: cl.number_format = fmt
    return cl

def header_row(ws, row_num, cols, bg=C["hdr_bg"], fg=C["hdr_fg"]):
    for ci, label in enumerate(cols, 1):
        cl = ws.cell(row_num, ci, label)
        cl.font      = Font(name="Arial", bold=True, color=fg, size=10)
        cl.fill      = hfill(bg)
        cl.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cl.border    = thin_border()
    ws.row_dimensions[row_num].height = 22

def set_widths(ws, widths_dict):
    for col, w in widths_dict.items():
        ws.column_dimensions[col].width = w


def build_report(matched, not_found, lookup_list, output_path, folder, generated):
    wb = Workbook()
    total     = len(lookup_list)
    n_comp    = sum(1 for m in matched if m["status"] == "Completed")
    n_canc    = sum(1 for m in matched if m["status"] == "Cancelled")
    n_other   = len(matched) - n_comp - n_canc
    n_missing = len(not_found)

    # ── Sheet 1: Summary ────────────────────────────────────────
    ws = wb.active
    ws.title = "📊 Summary"
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:E1")
    t = ws["A1"]
    t.value = "Sharegate Mailbox Lookup Report"
    t.font  = Font(name="Arial", bold=True, size=14, color=C["hdr_fg"])
    t.fill  = hfill(C["hdr_bg"])
    t.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 36

    ws.merge_cells("A2:E2")
    s = ws["A2"]
    s.value = (f"Generated: {generated}   |   Lookup list: {total} addresses   |   "
               f"Sharegate folder: {folder}")
    s.font  = Font(name="Arial", italic=True, size=9, color="6B7280")
    s.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 16

    rows_data = [
        (4, "Total addresses in lookup list",     total,     C["white"],        "1F2937"),
        (5, "✅  Found + Completed",              n_comp,    C["completed"],    C["completed_dk"]),
        (6, "🚫  Found + Cancelled / Failed",     n_canc,    C["cancelled"],    C["cancelled_dk"]),
        (7, "🔵  Found + Other status",            n_other,   C["inprog"],       C["inprog_dk"]),
        (8, "⏳  NOT found in any Sharegate log",  n_missing, C["not_found"],    C["not_found_dk"]),
    ]
    for rn, label, val, bg, fg in rows_data:
        c1 = ws.cell(rn, 1, label)
        c1.font = Font(name="Arial", bold=True, size=10, color=fg)
        c1.fill = hfill(bg); c1.border = thin_border()
        c1.alignment = Alignment(horizontal="right", vertical="center")
        c2 = ws.cell(rn, 2, val)
        c2.font = Font(name="Arial", size=10, bold=True, color=fg)
        c2.fill = hfill(bg); c2.border = thin_border()
        c2.alignment = Alignment(horizontal="left", vertical="center")
        pct = round(val / total * 100, 1) if total else 0
        c3 = ws.cell(rn, 3, pct / 100)
        c3.font = Font(name="Arial", size=10, color=fg)
        c3.fill = hfill(bg); c3.border = thin_border()
        c3.number_format = "0.0%"
        c3.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[rn].height = 18

    set_widths(ws, {"A": 36, "B": 10, "C": 10})

    # ── Sheet 2: Found ───────────────────────────────────────────
    ws2 = wb.create_sheet("✅🚫 Found in Sharegate")
    cols2 = [
        "Destination Email (Provided)", "Source Email (Sharegate)",
        "Status", "Successes", "Warnings", "Errors",
        "Server", "Scope", "Mail Range Detail",
        "Staging?", "Alias Changed?", "Started", "Ended", "ZIP File",
    ]
    header_row(ws2, 1, cols2)
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:{get_column_letter(len(cols2))}1"

    for idx, m in enumerate(sorted(matched, key=lambda x: x["provided"].lower())):
        r = idx + 2
        bg_status, fg_status = STATUS_COLORS.get(m["status"], (C["white"], "1F2937"))
        alt = C["white"] if idx % 2 == 0 else C["alt"]

        # Flag alias changes in the dest email cell
        dest_cell_bg = C["alias"] if m["alias_changed"] else alt
        dest_cell_fg = C["alias_dk"] if m["alias_changed"] else "1F2937"

        vals = [
            m["provided"],
            m["source"],
            m["status"],
            m["successes"],
            m["warnings"],
            m["errors"],
            m["server"],
            m["scope"],
            m["mail_label"],
            "Staging" if m["staging"] else "Production",
            "⚠ Yes" if m["alias_changed"] else "",
            m["started"],
            m["ended"] if m["ended"] and m["ended"].strip() not in ("", " ") else "",
            m["zip_file"],
        ]

        for ci, v in enumerate(vals, 1):
            if ci == 1:
                write_cell(ws2, r, ci, v, bg=dest_cell_bg, fg=dest_cell_fg)
            elif ci == 3:
                write_cell(ws2, r, ci, v, bg=bg_status, fg=fg_status, bold=True, align="center")
            elif ci in (4, 5, 6):
                write_cell(ws2, r, ci, v, bg=alt, align="right", fmt="#,##0")
            elif ci == 11 and m["alias_changed"]:
                write_cell(ws2, r, ci, v, bg=C["alias"], fg=C["alias_dk"], bold=True)
            else:
                write_cell(ws2, r, ci, v, bg=alt)
        ws2.row_dimensions[r].height = 15

    set_widths(ws2, {
        "A": 42, "B": 42, "C": 13, "D": 11, "E": 10, "F": 10,
        "G": 12, "H": 16, "I": 40, "J": 12, "K": 14, "L": 22, "M": 18, "N": 48,
    })

    # ── Sheet 3: Not Found ───────────────────────────────────────
    ws3 = wb.create_sheet("⏳ NOT in Sharegate")
    ws3.merge_cells("A1:B1")
    t3 = ws3["A1"]
    t3.value = f"⏳  {n_missing} address(es) NOT found in any Sharegate log"
    t3.font  = Font(name="Arial", bold=True, size=12, color=C["hdr_fg"])
    t3.fill  = hfill(C["hdr_bg"])
    t3.alignment = Alignment(horizontal="left", vertical="center")
    ws3.row_dimensions[1].height = 30

    ws3.merge_cells("A2:B2")
    note = ws3["A2"]
    note.value = ("These destination addresses were not matched in any Sharegate ZIP log. "
                  "They may not have been migrated yet, may use a different destination "
                  "address in Sharegate, or may belong to a different migration batch.")
    note.font  = Font(name="Arial", italic=True, size=9, color="6B7280")
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws3.row_dimensions[2].height = 32

    hdr3 = ws3.cell(3, 1, "Destination Email (Provided)")
    hdr3.font = Font(name="Arial", bold=True, color=C["hdr_fg"], size=10)
    hdr3.fill = hfill(C["hdr_bg"]); hdr3.border = thin_border()
    hdr3.alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[3].height = 18

    for idx, e in enumerate(sorted(not_found, key=str.lower)):
        r = idx + 4
        bg = C["white"] if idx % 2 == 0 else C["not_found"]
        cl = ws3.cell(r, 1, e)
        cl.font = Font(name="Arial", size=9, color=C["not_found_dk"])
        cl.fill = hfill(bg); cl.border = thin_border()
        cl.alignment = Alignment(horizontal="left", vertical="center")
        ws3.row_dimensions[r].height = 15

    ws3.freeze_panes = "A4"
    set_widths(ws3, {"A": 48})

    wb.save(output_path)
    print(f"\n✅  Report saved: {output_path}")


# ═══════════════════════════════════════════════════════════════
# Main
# ═══════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="Cross-reference destination email addresses against Sharegate migration logs"
    )
    parser.add_argument(
        "--list", required=True,
        help="Path to lookup list — .txt (one email per line) or .xlsx (first column)"
    )
    parser.add_argument(
        "--folder", default=".",
        help="Folder containing Sharegate ZIP log files (default: current directory)"
    )
    parser.add_argument(
        "--output", default="mailbox_lookup_report.xlsx",
        help="Output Excel filename (default: mailbox_lookup_report.xlsx)"
    )
    args = parser.parse_args()

    if not Path(args.folder).exists():
        print(f"ERROR: Folder not found: {args.folder}"); sys.exit(1)

    generated = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"\n{'─'*60}")
    print(f"  Sharegate Mailbox Lookup Tool")
    print(f"{'─'*60}")

    # 1. Load lookup list
    print(f"\n[1/3] Loading lookup list...")
    lookup_list = load_lookup_list(args.list)

    # 2. Load and deduplicate Sharegate logs
    print(f"\n[2/3] Loading Sharegate ZIP logs from: {args.folder}")
    all_records = load_sharegate_logs(args.folder)
    print(f"  Raw records parsed: {len(all_records):,}")
    latest_by_dest = deduplicate(all_records)
    print(f"  Unique destination mailboxes (deduped): {len(latest_by_dest):,}")

    # 3. Run lookup
    print(f"\n[3/3] Matching {len(lookup_list)} addresses...")
    matched, not_found = run_lookup(lookup_list, latest_by_dest)

    n_comp  = sum(1 for m in matched if m["status"] == "Completed")
    n_canc  = sum(1 for m in matched if m["status"] == "Cancelled")
    n_other = len(matched) - n_comp - n_canc

    print(f"\n{'─'*60}")
    print(f"  Total checked          : {len(lookup_list):>6,}")
    print(f"  Found + Completed      : {n_comp:>6,}  ({n_comp/len(lookup_list)*100:.1f}%)")
    print(f"  Found + Cancelled      : {n_canc:>6,}  ({n_canc/len(lookup_list)*100:.1f}%)")
    if n_other:
        print(f"  Found + Other status   : {n_other:>6,}  ({n_other/len(lookup_list)*100:.1f}%)")
    print(f"  NOT found in any log   : {len(not_found):>6,}  ({len(not_found)/len(lookup_list)*100:.1f}%)")
    print(f"{'─'*60}")

    if not_found:
        print(f"\n  Addresses NOT found:")
        for e in sorted(not_found, key=str.lower):
            print(f"    {e}")

    # 4. Build Excel report
    build_report(matched, not_found, lookup_list,
                 Path(args.output), args.folder, generated)
    print(f"  Sheets: 📊 Summary | ✅🚫 Found in Sharegate | ⏳ NOT in Sharegate")


if __name__ == "__main__":
    main()