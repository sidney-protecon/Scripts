#!/usr/bin/env python3
"""
Sharegate Migration Dashboard Analyzer
=======================================
Reads all Sharegate migration ZIP files from a folder and generates
an HTML dashboard with migration statistics.

RE-MIGRATION / DUPLICATE HANDLING:
  Only the latest run per source email is counted in KPIs and scope
  breakdowns. Earlier runs are preserved in the Re-migration History section.

MIGRATION SCOPE DETECTION:
  Parses the "Copy options" field from the Mailbox copy meta-row to extract:
    - Mail time range (full history vs date-bounded)
    - Which content types were copied (mail, contacts, calendars, rules, etc.)
    - Archive, deleted mail, junk mail inclusion

Usage:
    python sharegate_migration_analyzer.py
    python sharegate_migration_analyzer.py --folder "C:\\MigrationLogs" --output dashboard.html

Requirements:
    pip install pandas

Version     : 1.1.0
Author      : Sidney Robin, ProteconCorp, LLC
Assisted by : ProteconCorp, LLC's commercially containerized AI
Contact     : sidney.robin@protecontech.com
Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
              authorization from ProteconCorp, LLC.
Updated     : 2026-12-09

Changelog
1.1.0 (2026-12-09) Client-neutral: client mailbox addresses removed from a code comment;
                   --version added; comment decoration in # comments made ASCII (dashboard
                   text unchanged). Bug fix: emoji in console messages raised
                   UnicodeEncodeError when the console encoding is cp1252 (for example output
                   redirected from Windows PowerShell), stopping the run before the dashboard
                   was written; console messages are now ASCII. Labelled attribution block. No
                   change to parsing, dedup or dashboard output.
1.0.0              Earlier unversioned releases; their history is kept in the client project
                   records, not in this script.
"""

__version__ = "1.1.0"

import argparse
import sys
import zipfile
import re
from collections import Counter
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
    print("ERROR: pandas is required. Run: pip install pandas")
    sys.exit(1)


# ---------------------------------------------
# Copy options / migration scope parser
# ---------------------------------------------

def parse_copy_options(text):
    if not isinstance(text, str) or not text.strip():
        return {}
    clean = text.replace('\t', '\n')
    patterns = {
        "operation_id":          r"Operation Id[:\s]+([^\n]+)",
        "copy_mail":             r"Copy mail[:\s]+(True|False)",
        "mail_range_start":      r"Mail time range start[:\s]+([^\n]+)",
        "mail_range_end":        r"Mail time range end[:\s]+([^\n]+)",
        "copy_deleted_mail":     r"Copy deleted mail[:\s]+(True|False)",
        "copy_junk_mail":        r"Copy junk mail[:\s]+(True|False)",
        "copy_archive":          r"Copy In-Place Archive[:\s]+(True|False)",
        "copy_contacts":         r"Copy contacts[:\s]+(True|False)",
        "copy_rules":            r"Copy rules[:\s]+(True|False)",
        "copy_calendars":        r"Copy calendars[:\s]+(True|False)",
        "calendar_events_start": r"Calendar events start date[:\s]+([^\n]+?)(?:Create new meeting|$)",
        "create_meeting_link":   r"Create new meeting link[:\s]+(True|False)",
    }
    result = {}
    for key, pattern in patterns.items():
        m = re.search(pattern, clean, re.IGNORECASE | re.MULTILINE)
        if m:
            result[key] = m.group(1).strip()
    return result


def bool_val(opts, key):
    v = opts.get(key, "").lower()
    if v == "true":  return True
    if v == "false": return False
    return None


def mail_range_label(opts):
    """
    Human-readable label. Also determines the scope_bucket used for filtering.
    Returns one of:
      'Full history (all mail)'
      'From <date> → Today (~N days)'   ← date-bounded
      'Date range: <start> → <end>'     ← date-bounded
      'All mail up to <end>'            ← date-bounded
      'Mail not copied'
    """
    if not opts:
        return "Not available"
    if not bool_val(opts, "copy_mail"):
        return "Mail not copied"

    start       = opts.get("mail_range_start", "").strip()
    end         = opts.get("mail_range_end",   "").strip()
    start_lower = start.lower()
    end_lower   = end.lower()

    if start_lower in ("beginning of time", "all", "", "beginning"):
        if end_lower in ("today", "now", "end of time", ""):
            return "Full history (all mail)"
        # Strip ISO time component from end date for clean display
        end_display = re.sub(r'T\\d{2}:\\d{2}:\\d{2}Z?$', '', end).strip()
        return f"All mail up to {end_display}"

    days_str = ""
    # FIX A: include ISO 8601 with time+Z (e.g. 2025-10-26T15:36:50Z)
    for fmt in ("%Y-%m-%dT%H:%M:%SZ", "%Y-%m-%dT%H:%M:%S",
                "%Y-%m-%d", "%m/%d/%Y", "%d/%m/%Y", "%m-%d-%Y"):
        try:
            start_dt = datetime.strptime(start, fmt)
            days = (datetime.now() - start_dt).days
            days_str = f" (~{days:,} days)"
            break
        except ValueError:
            continue

    if end_lower in ("today", "now", ""):
        return f"From {start} → Today{days_str}"
    return f"Date range: {start} → {end}"


def scope_bucket(label):
    """
    Map a mail_range_label to one of four filter buckets.
    This is stored on each record and used as a data-attribute in the HTML
    so the JS filter can match it exactly — no fuzzy string matching in the browser.
    """
    if label == "Full history (all mail)":
        return "full"
    if label == "Mail not copied":
        return "no-mail"
    if label == "Not available":
        return "unknown"
    return "date-bounded"   # 'From …', 'Date range: …', 'All mail up to …'


# ---------------------------------------------
# Helpers
# ---------------------------------------------

def find_file_in_zip(zf, pattern):
    for name in zf.namelist():
        if pattern.lower() in name.lower():
            return name
    return None


def read_csv_from_zip(zf, filename):
    try:
        with zf.open(filename) as f:
            raw = f.read().decode("utf-8-sig", errors="replace")
            return pd.read_csv(StringIO(raw), low_memory=False)
    except Exception as e:
        print(f"  [WARN] Could not read {filename}: {e}")
        return None


def parse_size(text):
    if not isinstance(text, str):
        return 0.0
    m = re.search(r"([\d,.]+)\s*(GB|MB|KB)", text, re.IGNORECASE)
    if not m:
        return 0.0
    value = float(m.group(1).replace(",", ""))
    unit = m.group(2).upper()
    if unit == "GB": return value * 1024
    if unit == "KB": return value / 1024
    return value


def determine_status(row, meta_details=""):
    """
    Maps Sharegate status values to display status.

    "In Progress" = Processing with NO cancellation signal and NO Ended date.
                This means Sharegate was actively copying at export time —
                equivalent to "In Progress" shown in the Sharegate Tasks UI.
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
            return "In Progress"
        # Has an Ended date but no cancel signal = completed normally
        return "Completed"
    if "completed with errors" in s or "partial" in s:
        return "Partial"
    if "completed" in s or "success" in s:
        return "Completed"
    if "fail" in s or "error" in s:
        return "Failed"
    return "Unknown"




def parse_started_dt(s):
    s = str(s).strip()
    for fmt in ("%Y-%m-%d %I:%M:%S %p", "%Y-%m-%d %H:%M:%S",
                "%m/%d/%Y %I:%M:%S %p", "%m/%d/%Y %H:%M:%S"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def extract_zip_sort_key(name):
    m = re.match(r"^(\d{6}-\d+)", name)
    return m.group(1) if m else name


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




def is_staging(dest_email):
    """
    Returns True when the destination address is a staging tenant.
    Matches any domain containing '-staging.' (case-insensitive).
    """
    return bool(re.search(r'@[\w.]*-staging\.', dest_email, re.IGNORECASE))


# ---------------------------------------------
# Core parsing
# ---------------------------------------------

def process_zip(zip_path):
    print(f"  Reading: {zip_path.name}")
    try:
        zf = zipfile.ZipFile(zip_path, "r")
    except zipfile.BadZipFile:
        print(f"  [SKIP] Not a valid ZIP: {zip_path.name}")
        return None

    summary_file = find_file_in_zip(zf, "0_summary")
    errors_file  = find_file_in_zip(zf, "1_errors")

    if not summary_file:
        print(f"  [SKIP] No summary CSV in {zip_path.name}")
        zf.close()
        return None

    df_sum = read_csv_from_zip(zf, summary_file)
    df_err = read_csv_from_zip(zf, errors_file) if errors_file else pd.DataFrame()
    zf.close()

    if df_sum is None or df_sum.empty:
        return None

    # Migration scope from the "Mailbox copy" meta row
    meta = df_sum[df_sum["User name"].str.strip().str.lower() == "mailbox copy"]
    copy_opts   = {}
    meta_detail = ""  # FIX 6: capture cancellation signal from meta row
    if not meta.empty:
        copy_opts   = parse_copy_options(str(meta.iloc[0].get("Copy options", "")))
        meta_detail = str(meta.iloc[0].get("Details", ""))

    ml    = mail_range_label(copy_opts)
    sbkt  = scope_bucket(ml)

    error_types = {}
    if not df_err.empty and "Type" in df_err.columns:
        error_types = df_err["Type"].value_counts().to_dict()

    mailbox_rows = df_sum[
        df_sum["User name"].notna() &
        (~df_sum["User name"].str.strip().str.lower().isin(["mailbox copy", ""]))
    ]

    results = []
    for _, row in mailbox_rows.iterrows():
        started_str = str(row.get("Started", "")).strip()
        size_mb = parse_size(str(row.get("Copy options", "")))
        if size_mb == 0:
            size_mb = parse_size(str(row.get("Details", "")))

        results.append({
            "zip_file":       zip_path.name,
            "zip_sort_key":   extract_zip_sort_key(zip_path.name),
            "server":         extract_server(zip_path.name),
            "user_name":      str(row.get("User name", "")).strip(),
            # FIX C: strip "Disabled_" / "disabled_" prefix Sharegate sometimes
            # adds to decommissioned mailboxes - it breaks exact + fuzzy matching
            "source_email":   re.sub(r"(?i)^disabled_", "",
                                  str(row.get("Email address", "")).strip()).lower(),
            "dest_email":     str(row.get("Destination email address", "")).strip(),
            "staging":        is_staging(str(row.get("Destination email address", ""))),
            # FIX D: flag when source and destination local-parts differ
            # (e.g. sales-emea@contoso.com -> emeapricelists@fabrikam.com)
            "addr_mismatch":  (
                re.sub(r"(?i)^disabled_", "",
                       str(row.get("Email address", "")).strip()).lower().split("@")[0]
                !=
                str(row.get("Destination email address", "")).strip().lower().split("@")[0]
            ),
            "status":         determine_status(row, meta_detail),  # FIX 2+3+6
            "raw_status":     str(row.get("Status", "")).strip(),
            "successes":      int(row.get("Successes", 0) or 0),
            "warnings":       int(row.get("Warnings",  0) or 0),
            "errors":         int(row.get("Errors",    0) or 0),
            "size_mb":        size_mb,
            "started":        started_str,
            "started_dt":     parse_started_dt(started_str),
            "ended":          str(row.get("Ended", "")).strip(),
            "error_types":    error_types,
            "copy_opts":      copy_opts,
            "mail_label":     ml,
            "scope_bucket":   sbkt,
        })
        # FIX 5+E: "Incomplete" rows often carry artefact counts (<=15)
        # from Sharegate's account-check phase. Zero them only when the
        # count is small enough to be an artefact, not a partial migration.
        last = results[-1]
        if last["status"] == "Cancelled" and "incomplete" in last["raw_status"].lower():
            if last["successes"] <= 15:   # artefact threshold
                last["successes"] = 0
                last["warnings"]  = 0
                last["errors"]    = 0
            # else: real partial data - preserve it

    return results


# ---------------------------------------------
# Deduplication (status AND scope - latest run wins)
# ---------------------------------------------

def deduplicate(all_records):
    """
    For each unique source_email keep only the LATEST run.
    The scope fields (copy_opts, mail_label, scope_bucket) on superseded records
    are intentionally discarded — they never enter any KPI or scope count.
    """
    groups = {}
    for r in all_records:
        key = r["source_email"] or r["user_name"].lower()
        groups.setdefault(key, []).append(r)

    latest     = []
    superseded = []

    for email, runs in groups.items():
        if len(runs) == 1:
            latest.append(runs[0])
            continue

        def sort_key(r):
            # FIX: status priority as tiebreaker - Completed beats Cancelled
            # when timestamps and sort keys are identical (same-op re-exports)
            # Lower priority number = better status = sorts LAST in DESC = wins
            status_prio = _STATUS_PRIORITY.get(r.get("status", "Unknown"), 99)
            return (r["started_dt"] or datetime.min, r["zip_sort_key"],
                    -status_prio, r["zip_file"])

        sorted_runs = sorted(runs, key=sort_key, reverse=True)
        latest.append(sorted_runs[0])
        superseded.extend(sorted_runs[1:])
        print(f"  [DEDUP] {email}: {len(runs)} runs - "
              f"keeping '{sorted_runs[0]['zip_file']}' "
              f"(started {sorted_runs[0]['started']}), "
              f"superseding {len(sorted_runs)-1}")

    return latest, superseded


# ---------------------------------------------
# HTML helpers
# ---------------------------------------------

def fmt_mb(mb):
    return f"{mb/1024:.2f} GB" if mb >= 1024 else f"{mb:.1f} MB"


def status_color(s):
    return {"Completed":"#22c55e","Failed":"#ef4444","Partial":"#f59e0b",
            "In Progress":"#3b82f6","In Progress":"#60a5fa","Unknown":"#94a3b8"}.get(s,"#94a3b8")


def yn(opts, key):
    v = bool_val(opts, key)
    if v is True:  return '<span style="color:#22c55e">✓</span>'
    if v is False: return '<span style="color:#ef4444">✗</span>'
    return '<span style="color:#94a3b8">—</span>'


def addr_mismatch_badge(r):
    """FIX D: badge shown when source and dest local-parts differ."""
    if not r.get("addr_mismatch"):
        return ""
    src_local = r.get("source_email","").split("@")[0]
    dst_local = r.get("dest_email","").split("@")[0]
    return (f'<div style="font-size:0.65rem;color:#f59e0b;font-family:JetBrains Mono,monospace;'
            f'margin-top:2px" title="Source: {src_local} → Dest: {dst_local}">'
            f'⚠ alias change</div>')


def scope_cell_html(r):
    opts  = r.get("copy_opts", {})
    label = r.get("mail_label", "Not available")

    if label == "Full history (all mail)":
        label_html = f'<span style="color:#22c55e;font-weight:700">{label}</span>'
    elif label in ("Mail not copied", "Not available"):
        label_html = f'<span style="color:#94a3b8">{label}</span>'
    else:
        label_html = f'<span style="color:#f59e0b;font-weight:700">{label}</span>'

    if not opts:
        return label_html

    extras = []
    if bool_val(opts, "copy_deleted_mail"): extras.append("Deleted")
    if bool_val(opts, "copy_junk_mail"):    extras.append("Junk")
    if bool_val(opts, "copy_archive"):      extras.append("Archive")
    extras_str = ", ".join(extras) if extras else "—"

    return f"""<div style="font-size:0.75rem;line-height:1.75;font-family:'JetBrains Mono',monospace">
      <div>{label_html}</div>
      <div style="color:var(--muted)">Extras: {extras_str}</div>
      <div>{yn(opts,'copy_contacts')} Contacts &nbsp;{yn(opts,'copy_calendars')} Cal &nbsp;{yn(opts,'copy_rules')} Rules</div>
    </div>"""


def cancel_reason(r):
    """
    Return a short human-readable explanation of WHY a mailbox was cancelled,
    derived from its raw_status and available detail fields.
    """
    s = str(r.get("raw_status", "")).strip().lower()
    if "incomplete" in s:
        return "Was queued in batch when operation was cancelled — never started copying"
    if "processing" in s or "in progress" in s:
        return "Was actively copying when operation was cancelled"
    if "cancelled" in s or "canceled" in s:
        return "Directly cancelled by Sharegate operator"
    return "Operation was cancelled"


def make_row(r, is_superseded=False):
    col    = status_color(r["status"])
    size   = fmt_mb(r["size_mb"]) if r["size_mb"] > 0 else "—"
    ended  = r["ended"] if r["ended"] and r["ended"].strip() not in ("", " ") else "—"
    dim    = ' style="opacity:0.5"' if is_superseded else ""
    remig  = '<span class="badge" style="background:#6366f1;margin-left:4px;font-size:0.62rem">RE-MIG</span>' if is_superseded else ""
    server = r.get("server", "Unknown")

    stag_attr = "true" if r.get("staging") else "false"

    # Cancellation reason - shown as a tooltip on the status badge and as a
    # data attribute so the Cancelled filter can surface it in a detail column
    c_reason = ""
    c_attr   = ""
    if r["status"] == "Cancelled":
        c_reason = cancel_reason(r)
        c_attr   = f' data-cancel="{c_reason}"'
        reason_html = (f'<div style="font-size:0.65rem;color:#ef4444;margin-top:2px;'
                       f'font-style:italic" title="{c_reason}">{c_reason}</div>')
    else:
        reason_html = ""

    return f"""<tr{dim} data-status="{r['status'].lower()}" data-scope="{r['scope_bucket']}" data-server="{server.lower()}" data-staging="{stag_attr}"{c_attr}>
      <td>{r['user_name']}{remig}</td>
      <td>{r['source_email']}</td>
      <td>{r['dest_email']}{addr_mismatch_badge(r)}</td>
      <td><span class="badge" style="background:{col}" title="{c_reason if c_reason else r['status']}">{r['status']}</span>{reason_html}</td>
      <td>{r['successes']:,}</td><td>{r['warnings']:,}</td><td>{r['errors']:,}</td>
      <td>{size}</td>
      <td>{scope_cell_html(r)}</td>
      <td><span style="font-family:'JetBrains Mono',monospace;font-size:0.8rem;color:var(--accent);font-weight:700">{server}</span></td>
      <td style="font-family:'JetBrains Mono',monospace;font-size:0.75rem">{r['started']}</td>
      <td style="font-family:'JetBrains Mono',monospace;font-size:0.75rem">{ended}</td>
      <td style="font-size:0.7rem;color:var(--muted);max-width:180px;word-break:break-word">{r['zip_file']}</td>
    </tr>"""


# ---------------------------------------------
# Scope summary card (deduped latest records only)
# ---------------------------------------------

def build_scope_card(latest):
    total = len(latest)

    # Count by bucket (deduped - superseded records never reach here)
    bucket_counts = Counter(r["scope_bucket"] for r in latest)
    label_counts  = Counter(r["mail_label"]   for r in latest)

    bucket_meta = {
        "full":         ("#22c55e", "Full History",    "full"),
        "date-bounded": ("#f59e0b", "Date-Bounded",    "date-bounded"),
        "no-mail":      ("#ef4444", "Mail Not Copied", "no-mail"),
        "unknown":      ("#94a3b8", "Unknown",          "unknown"),
    }

    scope_rows = ""
    for bucket, (color, display, _) in bucket_meta.items():
        cnt = bucket_counts.get(bucket, 0)
        if cnt == 0:
            continue
        pct = round(cnt / total * 100, 1)
        # List the specific labels inside this bucket
        sub_labels = [f"{lbl} ({c})" for lbl, c in label_counts.most_common()
                      if scope_bucket(lbl) == bucket]
        sub_html = f'<div style="font-size:0.7rem;color:var(--muted);margin-top:0.2rem">{"<br>".join(sub_labels)}</div>' if sub_labels else ""
        scope_rows += f"""
        <div style="padding:0.6rem 0;border-bottom:1px solid var(--border)">
          <div style="display:flex;align-items:center;gap:0.75rem">
            <div style="flex:1;font-size:0.85rem;color:{color};font-weight:700">{display}</div>
            <div style="font-family:'JetBrains Mono',monospace;font-size:0.8rem;color:var(--muted)">{cnt} mailbox(es) &nbsp; {pct}%</div>
          </div>
          {sub_html}
        </div>"""

    # Content-type checklist from first available opts
    sample_opts = next((r["copy_opts"] for r in latest if r.get("copy_opts")), {})

    def ck(key, label):
        v = bool_val(sample_opts, key)
        icon  = "✓" if v else ("✗" if v is False else "—")
        color = "#22c55e" if v else ("#ef4444" if v is False else "#94a3b8")
        return f'<div style="font-size:0.82rem;padding:0.28rem 0"><span style="color:{color};font-weight:700">{icon}</span> {label}</div>'

    checklist = (ck("copy_mail","Mail") + ck("copy_deleted_mail","Deleted mail")
               + ck("copy_junk_mail","Junk / spam mail") + ck("copy_archive","In-Place Archive")
               + ck("copy_contacts","Contacts") + ck("copy_calendars","Calendars")
               + ck("copy_rules","Inbox rules"))

    cal_start = sample_opts.get("calendar_events_start", "—").strip() or "—"
    op_id     = sample_opts.get("operation_id", "—")

    note = '<div style="font-size:0.72rem;color:var(--muted);font-family:\'JetBrains Mono\',monospace;margin-bottom:0.75rem">Unique mailboxes only — re-migrations deduplicated</div>'

    # -- Server breakdown (deduped latest only) --
    server_counts = Counter(r.get("server", "Unknown") for r in latest)
    server_rows = ""
    for srv, cnt in sorted(server_counts.items()):
        pct_s = round(cnt / total * 100, 1)
        # scope breakdown per server
        srv_scope = Counter(r["scope_bucket"] for r in latest if r.get("server") == srv)
        scope_pills = ""
        pill_colors = {"full":"#22c55e","date-bounded":"#f59e0b","no-mail":"#ef4444","unknown":"#94a3b8"}
        for bkt, bc in srv_scope.most_common():
            col = pill_colors.get(bkt, "#94a3b8")
            short = {"full":"Full","date-bounded":"Date-Bounded","no-mail":"No Mail","unknown":"?"}[bkt]
            scope_pills += f'<span style="background:{col}22;border:1px solid {col}66;border-radius:12px;padding:0.1rem 0.5rem;font-size:0.65rem;color:{col};font-family:JetBrains Mono,monospace;white-space:nowrap">{short} {bc}</span> '
        server_rows += f"""
        <div style="padding:0.55rem 0;border-bottom:1px solid var(--border)">
          <div style="display:flex;align-items:center;gap:0.75rem;flex-wrap:wrap">
            <div style="font-family:'JetBrains Mono',monospace;font-size:0.85rem;color:var(--accent);font-weight:700;min-width:90px">{srv}</div>
            <div style="font-size:0.8rem;color:var(--muted);font-family:'JetBrains Mono',monospace">{cnt} mailbox(es) &nbsp; {pct_s}%</div>
            <div style="display:flex;gap:0.3rem;flex-wrap:wrap">{scope_pills}</div>
          </div>
        </div>"""

    return f"""<div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:1.5rem;margin-bottom:2.5rem">
  <div style="background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:1.25rem 1.5rem">
    <div class="section-title" style="margin-bottom:0.75rem">Mail Migration Scope</div>
    {note}
    {scope_rows}
  </div>
  <div style="background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:1.25rem 1.5rem">
    <div class="section-title" style="margin-bottom:1rem">Content Types Included</div>
    {checklist}
    <div style="margin-top:0.75rem;padding-top:0.75rem;border-top:1px solid var(--border);font-size:0.75rem;color:var(--muted);font-family:'JetBrains Mono',monospace">
      <div><b>Calendar events from:</b> {cal_start}</div>
      <div style="margin-top:0.3rem;word-break:break-all"><b>Operation ID:</b> {op_id}</div>
    </div>
  </div>
  <div style="background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:1.25rem 1.5rem">
    <div class="section-title" style="margin-bottom:0.75rem">Server Breakdown</div>
    <div style="font-size:0.72rem;color:var(--muted);font-family:'JetBrains Mono',monospace;margin-bottom:0.75rem">Unique mailboxes only — scope pills show distribution</div>
    {server_rows}
  </div>
</div>"""


# ---------------------------------------------
# HTML generation
# ---------------------------------------------

def build_html(latest, superseded, output_path):
    total = len(latest)
    if total == 0:
        print("No records to render.")
        return

    completed   = [r for r in latest if r["status"] == "Completed"]
    failed      = [r for r in latest if r["status"] == "Failed"]
    partial     = [r for r in latest if r["status"] == "Partial"]
    in_progress = [r for r in latest if r["status"] == "In Progress"]
    in_progress = [r for r in latest if r["status"] == "In Progress"]
    not_started = [r for r in latest if r["status"] == "Not Started"]
    cancelled   = [r for r in latest if r["status"] == "Cancelled"]

    pct = lambda n: round(n / total * 100, 1) if total else 0
    pct_c = pct(len(completed))
    pct_k = pct(len(in_progress))
    pct_ns= pct(len(not_started))

    # Cancellation reason breakdown (after pct is defined)
    c_never_started = sum(1 for r in cancelled if "incomplete" in str(r.get("raw_status","")).lower())
    c_mid_copy      = sum(1 for r in cancelled if "processing" in str(r.get("raw_status","")).lower()
                          or "in progress" in str(r.get("raw_status","")).lower())
    c_direct        = len(cancelled) - c_never_started - c_mid_copy
    pct_canc        = pct(len(cancelled))
    pct_f = pct(len(failed))
    pct_p = pct(len(partial))
    pct_i = pct(len(in_progress))
    pct_k = pct(len(in_progress))

    total_size_mb = sum(r["size_mb"] for r in latest)
    mig_size_mb   = sum(r["size_mb"] for r in completed + partial)
    mig_items     = sum(r["successes"] for r in latest)
    total_errors  = sum(r["errors"]   for r in latest)
    total_warnings= sum(r["warnings"] for r in latest)
    remigrated    = len(set(r["source_email"] for r in superseded))
    total_zips    = len(set(r["zip_file"] for r in latest + superseded))
    generated     = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # Scope counts (for scope filter button labels) - deduped latest only
    bucket_counts = Counter(r["scope_bucket"] for r in latest)
    n_full    = bucket_counts.get("full", 0)
    n_bounded = bucket_counts.get("date-bounded", 0)
    n_nomail  = bucket_counts.get("no-mail", 0)
    n_unknown = bucket_counts.get("unknown", 0)

    # Server counts - deduped latest only
    server_counts_html = Counter(r.get("server", "Unknown") for r in latest)
    all_servers        = sorted(server_counts_html.keys())

    # Staging destination counts - deduped latest only
    n_staging     = sum(1 for r in latest if r.get("staging"))
    n_production  = total - n_staging
    pct_staging   = pct(n_staging)
    pct_production= pct(n_production)

    scope_card  = build_scope_card(latest)
    latest_rows = "\n".join(make_row(r) for r in sorted(latest, key=lambda r: r["source_email"]))

    # Re-migration section
    remig_email_groups = {}
    for r in superseded:
        remig_email_groups.setdefault(r["source_email"], []).append(r)

    remig_summary_rows = ""
    for email, runs in sorted(remig_email_groups.items()):
        lr = next(r for r in latest if r["source_email"] == email)
        remig_summary_rows += f"""<tr>
          <td>{email}</td>
          <td style="text-align:center;font-family:'JetBrains Mono',monospace">{len(runs)+1}</td>
          <td><span class="badge" style="background:{status_color(lr['status'])}">{lr['status']}</span></td>
          <td style="font-family:'JetBrains Mono',monospace;font-size:0.78rem">{lr['started']}</td>
          <td style="color:var(--muted);font-size:0.78rem">{', '.join(r['raw_status'] for r in runs)}</td>
        </tr>"""

    sup_rows = "\n".join(make_row(r, is_superseded=True)
                         for r in sorted(superseded, key=lambda r: (r["source_email"], r["started"])))

    remig_section = ""
    if superseded:
        remig_section = f"""
<div class="section-title" style="margin-top:2.5rem">Re-migration History
  <span style="font-size:0.72rem;color:var(--muted);text-transform:none;letter-spacing:0;font-weight:400;margin-left:0.75rem">Excluded from all KPI and scope calculations.</span>
</div>
<div class="callout callout-info" style="margin-bottom:1.5rem">
  <strong>{remigrated}</strong> mailbox(es) migrated more than once. Latest run per mailbox used in all counts above.
</div>
<div class="table-wrap" style="margin-bottom:1.5rem">
  <table><thead><tr>
    <th>Source Email</th><th>Total Runs</th><th>Latest Status</th><th>Latest Started</th><th>Previous Statuses</th>
  </tr></thead><tbody>{remig_summary_rows}</tbody></table>
</div>
<div class="section-title">All Runs Including Superseded</div>
<div class="table-wrap" style="margin-bottom:2.5rem">
  <table><thead><tr>
    <th>User</th><th>Source Email</th><th>Destination</th><th>Status</th>
    <th>Successes</th><th>Warnings</th><th>Errors</th><th>Size</th>
    <th>Migration Scope</th><th>Server</th><th>Started</th><th>Ended</th><th>ZIP File</th>
  </tr></thead><tbody>{latest_rows}{sup_rows}</tbody></table>
</div>"""

    dedup_badge   = f'<div class="dedup-badge">&#x1F501; Dedup active &mdash; {remigrated} re-migrated</div>' if remigrated else ""
    dedup_callout = f'<div class="callout callout-info" style="margin-bottom:2rem"><strong>&#x2139;&#xFE0F; Deduplication active:</strong> {remigrated} mailbox(es) appeared in multiple ZIPs. KPIs and scope counts reflect the latest run only.</div>' if remigrated else ""
    remig_kpi     = f'<div class="kpi" style="--kpi-color:#6366f1"><div class="kpi-label">Re-migrations</div><div class="kpi-value">{remigrated}</div><div class="kpi-sub">mailbox(es) run &gt;1 time</div></div>' if remigrated else ""
    staging_kpi   = (f'<div class="kpi" style="--kpi-color:#e879f9">'
                    f'<div class="kpi-label">Staging Dest.</div>'
                    f'<div class="kpi-value">{n_staging}</div>'
                    f'<div class="kpi-sub">{pct_staging}% of mailboxes</div></div>') if n_staging else ""

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Sharegate Migration Dashboard</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600&family=Syne:wght@400;700;800&display=swap');
  :root {{
    --bg:#0d1117;--surface:#161b22;--border:#30363d;--text:#e6edf3;--muted:#8b949e;
    --green:#22c55e;--red:#ef4444;--amber:#f59e0b;--blue:#3b82f6;
    --accent:#58a6ff;--purple:#a78bfa;--indigo:#6366f1;
  }}
  *{{box-sizing:border-box;margin:0;padding:0}}
  body{{background:var(--bg);color:var(--text);font-family:'Syne',sans-serif;min-height:100vh;padding:2rem}}
  header{{margin-bottom:2.5rem;display:flex;justify-content:space-between;align-items:flex-end;flex-wrap:wrap;gap:1rem}}
  header h1{{font-size:2rem;font-weight:800;letter-spacing:-0.03em;color:var(--accent)}}
  header p{{color:var(--muted);font-size:0.82rem;margin-top:0.3rem;font-family:'JetBrains Mono',monospace}}
  .dedup-badge{{display:flex;align-items:center;gap:0.5rem;background:rgba(99,102,241,0.12);border:1px solid rgba(99,102,241,0.35);border-radius:20px;padding:0.35rem 0.9rem;font-size:0.75rem;color:var(--indigo);font-family:'JetBrains Mono',monospace}}
  .kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(175px,1fr));gap:1rem;margin-bottom:2.5rem}}
  .kpi{{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:1.25rem 1.5rem;position:relative;overflow:hidden}}
  .kpi::before{{content:'';position:absolute;top:0;left:0;right:0;height:3px;background:var(--kpi-color,var(--accent))}}
  .kpi-label{{font-size:0.7rem;color:var(--muted);text-transform:uppercase;letter-spacing:0.09em;margin-bottom:0.5rem;font-family:'JetBrains Mono',monospace}}
  .kpi-value{{font-size:2rem;font-weight:800;color:var(--kpi-color,var(--text));line-height:1}}
  .kpi-sub{{font-size:0.75rem;color:var(--muted);margin-top:0.35rem;font-family:'JetBrains Mono',monospace}}
  .section-title{{font-size:0.9rem;font-weight:700;color:var(--accent);text-transform:uppercase;letter-spacing:0.1em;margin-bottom:1rem;padding-bottom:0.5rem;border-bottom:1px solid var(--border)}}
  .progress-section{{margin-bottom:2.5rem}}
  .prog-row{{display:flex;align-items:center;gap:1rem;margin-bottom:0.6rem}}
  .prog-label{{width:120px;font-size:0.85rem;color:var(--muted);flex-shrink:0}}
  .prog-bar-wrap{{flex:1;background:var(--border);border-radius:4px;height:12px;overflow:hidden}}
  .prog-bar{{height:100%;border-radius:4px}}
  .prog-pct{{width:50px;font-family:'JetBrains Mono',monospace;font-size:0.85rem;text-align:right}}
  .callout{{border-radius:8px;padding:0.85rem 1.1rem;font-size:0.82rem;font-family:'JetBrains Mono',monospace;margin-bottom:1rem}}
  .callout-info{{background:rgba(99,102,241,0.08);border:1px solid rgba(99,102,241,0.25);color:#a5b4fc}}

  /* ── Filter bar ── */
  .filter-bar{{display:flex;gap:0.5rem;flex-wrap:wrap;margin-bottom:1rem;align-items:center}}
  .filter-btn{{
    padding:0.35rem 1rem;border-radius:20px;border:1px solid var(--border);
    background:var(--surface);color:var(--muted);cursor:pointer;
    font-family:'JetBrains Mono',monospace;font-size:0.75rem;transition:all 0.2s;
  }}
  .filter-btn:hover{{border-color:var(--accent);color:var(--accent);background:rgba(88,166,255,0.08)}}
  .filter-btn.active-status{{border-color:var(--accent);color:var(--accent);background:rgba(88,166,255,0.12);font-weight:700}}
  .filter-btn.active-scope-full{{border-color:var(--green);color:var(--green);background:rgba(34,197,94,0.10);font-weight:700}}
  .filter-btn.active-scope-bounded{{border-color:var(--amber);color:var(--amber);background:rgba(245,158,11,0.10);font-weight:700}}
  .filter-btn.active-scope-nomail{{border-color:var(--red);color:var(--red);background:rgba(239,68,68,0.10);font-weight:700}}
  .filter-btn.active-server{{border-color:var(--accent);color:var(--accent);background:rgba(88,166,255,0.15);font-weight:700}}
  .filter-btn.active-dest{{border-color:#e879f9;color:#e879f9;background:rgba(232,121,249,0.12);font-weight:700}}
  .filter-divider{{width:1px;height:24px;background:var(--border);margin:0 0.25rem;flex-shrink:0}}
  .filter-label{{font-size:0.68rem;color:var(--muted);font-family:'JetBrains Mono',monospace;text-transform:uppercase;letter-spacing:0.07em;align-self:center}}
  .search-box{{
    padding:0.45rem 1rem;background:var(--surface);border:1px solid var(--border);
    border-radius:20px;color:var(--text);font-family:'JetBrains Mono',monospace;
    font-size:0.78rem;outline:none;width:220px;margin-left:auto;
  }}
  .search-box:focus{{border-color:var(--accent)}}

  .table-wrap{{overflow-x:auto;border-radius:10px;border:1px solid var(--border);margin-bottom:2.5rem}}
  table{{width:100%;border-collapse:collapse;font-size:0.82rem}}
  thead th{{background:var(--surface);padding:0.7rem 1rem;text-align:left;font-family:'JetBrains Mono',monospace;font-size:0.68rem;text-transform:uppercase;letter-spacing:0.07em;color:var(--muted);border-bottom:1px solid var(--border);white-space:nowrap}}
  tbody tr{{border-bottom:1px solid var(--border);transition:background 0.15s}}
  tbody tr:hover{{background:rgba(88,166,255,0.04)}}
  tbody tr:last-child{{border-bottom:none}}
  tbody td{{padding:0.65rem 1rem;color:var(--text);vertical-align:top}}
  .badge{{display:inline-block;padding:0.2rem 0.65rem;border-radius:20px;font-size:0.68rem;font-weight:700;color:#fff;font-family:'JetBrains Mono',monospace}}
  .no-results{{text-align:center;padding:3rem;color:var(--muted);font-family:'JetBrains Mono',monospace}}
  footer{{margin-top:3rem;text-align:center;color:var(--muted);font-size:0.72rem;font-family:'JetBrains Mono',monospace;padding-bottom:1rem}}
  .active-filters-bar{{
    display:none;align-items:center;gap:0.5rem;flex-wrap:wrap;
    margin-bottom:0.75rem;font-size:0.75rem;font-family:'JetBrains Mono',monospace;color:var(--muted);
  }}
  .active-filters-bar.visible{{display:flex}}
  .filter-chip{{
    background:rgba(88,166,255,0.1);border:1px solid rgba(88,166,255,0.3);
    border-radius:20px;padding:0.2rem 0.65rem;color:var(--accent);font-size:0.72rem;
    cursor:pointer;
  }}
  .filter-chip:hover{{background:rgba(239,68,68,0.1);border-color:var(--red);color:var(--red)}}
</style>
</head>
<body>

<header>
  <div>
    <h1>&#x26A1; Sharegate Migration Dashboard</h1>
    <p>Generated: {generated} &nbsp;&middot;&nbsp; {total_zips} ZIP(s) &nbsp;&middot;&nbsp;
      <strong style="color:var(--text)">{total}</strong> unique mailboxes
      {"&nbsp;&middot;&nbsp;<span style='color:var(--indigo)'>" + str(remigrated) + " re-migrated</span>" if remigrated else ""}
    </p>
  </div>
  {dedup_badge}
</header>

{dedup_callout}

<!-- KPI cards -->
<div class="kpi-grid">
  <div class="kpi" style="--kpi-color:var(--green)">
    <div class="kpi-label">Completed</div><div class="kpi-value">{pct_c}%</div>
    <div class="kpi-sub">{len(completed)} of {total} mailboxes</div>
  </div>
  <div class="kpi" style="--kpi-color:var(--red)">
    <div class="kpi-label">Cancelled</div><div class="kpi-value">{pct_canc}%</div>
    <div class="kpi-sub">{len(cancelled)} of {total} mailboxes</div>
    {"" if not cancelled else f'<div style="font-size:0.68rem;margin-top:4px;color:#fca5a5;text-align:left;line-height:1.5">Never started: {c_never_started}<br>Mid-copy: {c_mid_copy}<br>Direct cancel: {c_direct}</div>'}
  </div>
  {"" if not in_progress else f'<div class="kpi" style="--kpi-color:#60a5fa"><div class="kpi-label">&#x1F504; In Progress</div><div class="kpi-value">{len(in_progress):,}</div><div class="kpi-sub">actively migrating at export</div></div>'}
  {"" if not not_started else f'<div class="kpi" style="--kpi-color:#0ea5e9"><div class="kpi-label">&#x23F8; Not Started</div><div class="kpi-value">{len(not_started):,}</div><div class="kpi-sub">queued, not yet begun</div></div>'}
  <div class="kpi" style="--kpi-color:var(--accent)">
    <div class="kpi-label">Items Migrated</div><div class="kpi-value">{mig_items:,}</div>
    <div class="kpi-sub">successes (latest runs)</div>
  </div>
  <div class="kpi" style="--kpi-color:var(--purple)">
    <div class="kpi-label">Migrated Size</div>
    <div class="kpi-value">{fmt_mb(mig_size_mb) if mig_size_mb > 0 else 'N/A'}</div>
    <div class="kpi-sub">total: {fmt_mb(total_size_mb) if total_size_mb > 0 else 'N/A'}</div>
  </div>
  <div class="kpi" style="--kpi-color:var(--red)">
    <div class="kpi-label">Errors</div><div class="kpi-value">{total_errors:,}</div>
    <div class="kpi-sub">{total_warnings:,} warnings</div>
  </div>
  {remig_kpi}
  {staging_kpi}
</div>

<!-- Progress bars -->
<div class="progress-section">
  <div class="section-title">Overall Migration Progress (latest run per mailbox)</div>
  <div class="prog-row"><div class="prog-label">Completed</div>
    <div class="prog-bar-wrap"><div class="prog-bar" style="width:{pct_c}%;background:var(--green)"></div></div>
    <div class="prog-pct" style="color:var(--green)">{pct_c}%</div></div>
  <div class="prog-row"><div class="prog-label">Partial</div>
    <div class="prog-bar-wrap"><div class="prog-bar" style="width:{pct_p}%;background:var(--amber)"></div></div>
    <div class="prog-pct" style="color:var(--amber)">{pct_p}%</div></div>
  <div class="prog-row"><div class="prog-label">Failed</div>
    <div class="prog-bar-wrap"><div class="prog-bar" style="width:{pct_f}%;background:var(--red)"></div></div>
    <div class="prog-pct" style="color:var(--red)">{pct_f}%</div></div>
  {"" if not in_progress else f'<div class="prog-row"><div class="prog-label">In Progress</div><div class="prog-bar-wrap"><div class="prog-bar" style="width:{pct_k}%;background:#60a5fa"></div></div><div class="prog-pct" style="color:#60a5fa">{pct_k}%</div></div>'}
  {"" if not not_started else f'<div class="prog-row"><div class="prog-label">Not Started</div><div class="prog-bar-wrap"><div class="prog-bar" style="width:{pct_ns}%;background:#0ea5e9"></div></div><div class="prog-pct" style="color:#0ea5e9">{pct_ns}%</div></div>'}
</div>

<!-- Scope summary cards -->
{scope_card}

<!-- ══════════════════════════════════════════
     MAILBOX TABLE  with dual-axis filter bar
     ══════════════════════════════════════════ -->
<div class="section-title">Mailbox Detail — Latest Run Only</div>

<div class="filter-bar">
  <!-- Status axis -->
  <span class="filter-label">Status</span>
  <button class="filter-btn active-status" data-axis="status" data-val="all"    onclick="setFilter(this)">All ({total})</button>
  <button class="filter-btn"              data-axis="status" data-val="completed" onclick="setFilter(this)">&#x2705; Completed ({len(completed)})</button>
  <button class="filter-btn"              data-axis="status" data-val="cancelled" onclick="setFilter(this)">&#x1F6AB; Cancelled ({len([r for r in latest if r["status"]=="Cancelled"])})</button>
  {"" if not in_progress else f'<button class="filter-btn" data-axis="status" data-val="in progress" onclick="setFilter(this)">&#x1F504; In Progress ({len(in_progress)})</button>'}
  {"" if not not_started else f'<button class="filter-btn" data-axis="status" data-val="not started" onclick="setFilter(this)">&#x23F8; Not Started ({len(not_started)})</button>'}
  {"" if not in_progress else f'<button class="filter-btn" data-axis="status" data-val="in progress" onclick="setFilter(this)">&#x1F504; In Progress ({len(in_progress)})</button>'}
  {"" if not partial else f'<button class="filter-btn" data-axis="status" data-val="partial" onclick="setFilter(this)">&#x26A0;&#xFE0F; Partial ({len(partial)})</button>'}

  <div class="filter-divider"></div>

  <!-- Scope axis -->
  <span class="filter-label">Scope</span>
  <button class="filter-btn active-scope-full"    data-axis="scope" data-val="all"          onclick="setFilter(this)">All Scopes</button>
  <button class="filter-btn"                      data-axis="scope" data-val="full"         onclick="setFilter(this)">&#x1F7E2; Full History ({n_full})</button>
  <button class="filter-btn"                      data-axis="scope" data-val="date-bounded" onclick="setFilter(this)">&#x1F7E1; Date-Bounded ({n_bounded})</button>
  {"" if n_nomail == 0 else f'<button class="filter-btn" data-axis="scope" data-val="no-mail" onclick="setFilter(this)">&#x1F534; No Mail ({n_nomail})</button>'}
  {"" if n_unknown == 0 else f'<button class="filter-btn" data-axis="scope" data-val="unknown" onclick="setFilter(this)">&#x26AA; Unknown ({n_unknown})</button>'}

  <div class="filter-divider"></div>

  <!-- Server axis -->
  <span class="filter-label">Server</span>
  <button class="filter-btn active-server" data-axis="server" data-val="all" onclick="setFilter(this)">All Servers ({total})</button>
  {"".join(f'<button class="filter-btn" data-axis="server" data-val="{srv.lower()}" onclick="setFilter(this)">&#x1F5A5; {srv} ({server_counts_html[srv]})</button>' for srv in all_servers)}

  <div class="filter-divider"></div>

  <!-- Destination axis -->
  <span class="filter-label">Destination</span>
  <button class="filter-btn active-dest" data-axis="dest" data-val="all" onclick="setFilter(this)">All ({total})</button>
  <button class="filter-btn" data-axis="dest" data-val="production" onclick="setFilter(this)">&#x1F7E2; Production ({n_production})</button>
  {"" if n_staging == 0 else f'<button class="filter-btn" data-axis="dest" data-val="staging" onclick="setFilter(this)">&#x1F7E3; Staging ({n_staging})</button>'}

  <input class="search-box" id="searchBox" type="text" placeholder="Search&#x2026;" oninput="applyFilters()">

  <!-- Cancellation reason panel — shown when Cancelled filter is active -->
  <div id="cancelReasonPanel" style="display:none;margin-bottom:1rem;background:var(--surface);
       border:1px solid #fca5a5;border-radius:0.6rem;padding:1rem">
    <div style="font-size:0.9rem;font-weight:700;color:#ef4444;margin-bottom:0.5rem">
      🚫 Cancellation Reason Breakdown
      <span style="font-size:0.75rem;font-weight:400;color:var(--muted);margin-left:0.5rem">
        (visible mailboxes only — updates with other filters)
      </span>
    </div>
    <div id="cancelReasonList"></div>
  </div>
</div>

<!-- Active-filter chips strip -->
<div class="active-filters-bar" id="activeFiltersBar">
  <span>Filtered by:</span>
  <span class="filter-chip" id="chipStatus" onclick="clearFilter('status')"></span>
  <span class="filter-chip" id="chipScope"  onclick="clearFilter('scope')"></span>
  <span class="filter-chip" id="chipServer" onclick="clearFilter('server')"></span>
  <span class="filter-chip" id="chipDest"   onclick="clearFilter('dest')"></span>
</div>

<div class="table-wrap">
  <table id="mailboxTable">
    <thead><tr>
      <th>User</th><th>Source Email</th><th>Destination</th><th>Status</th>
      <th>Successes</th><th>Warnings</th><th>Errors</th><th>Size</th>
      <th>Migration Scope</th><th>Server</th><th>Started</th><th>Ended</th><th>ZIP File</th>
    </tr></thead>
    <tbody id="tableBody">{latest_rows}</tbody>
  </table>
  <div id="noResults" class="no-results" style="display:none">No mailboxes match the selected filters.</div>
</div>

{remig_section}

<footer>Sharegate Migration Analyzer &nbsp;&middot;&nbsp; Generated {generated} &nbsp;&middot;&nbsp; Dedup: latest-run-wins per source email</footer>

<script>
// ── state: three independent filter axes ──
const state = {{ status: 'all', scope: 'all', server: 'all', dest: 'all' }};

const scopeActiveClass = {{
  all:            'active-scope-full',
  full:           'active-scope-full',
  'date-bounded': 'active-scope-bounded',
  'no-mail':      'active-scope-nomail',
  unknown:        'active-scope-full',
}};

function setFilter(btn) {{
  const axis = btn.dataset.axis;
  const val  = btn.dataset.val;
  state[axis] = val;

  document.querySelectorAll(`[data-axis="${{axis}}"]`).forEach(b => {{
    b.classList.remove('active-status','active-scope-full','active-scope-bounded',
                       'active-scope-nomail','active-server','active-dest');
  }});

  if (axis === 'status')       btn.classList.add('active-status');
  else if (axis === 'scope')   btn.classList.add(scopeActiveClass[val] || 'active-scope-full');
  else if (axis === 'server')  btn.classList.add('active-server');
  else if (axis === 'dest')    btn.classList.add('active-dest');

  applyFilters();
  toggleCancelPanel(val === 'cancelled' && axis === 'status');
}}

function clearFilter(axis) {{
  state[axis] = 'all';
  const allBtn = document.querySelector(`[data-axis="${{axis}}"][data-val="all"]`);
  if (allBtn) setFilter(allBtn);
}}

function toggleCancelPanel(show) {{
  const panel = document.getElementById('cancelReasonPanel');
  if (!panel) return;
  panel.style.display = show ? 'block' : 'none';
  if (!show) return;

  // Tally cancellation reasons from visible rows
  const counts = {{}};
  document.querySelectorAll('#tableBody tr').forEach(row => {{
    if (row.style.display === 'none') return;
    const reason = row.dataset.cancel;
    if (reason) counts[reason] = (counts[reason] || 0) + 1;
  }});

  const total = Object.values(counts).reduce((a,b) => a+b, 0);
  const list  = document.getElementById('cancelReasonList');
  list.innerHTML = Object.entries(counts)
    .sort((a,b) => b[1]-a[1])
    .map(([reason, n]) => {{
      const pct = total > 0 ? ((n/total)*100).toFixed(1) : 0;
      return `<div style="display:flex;align-items:center;gap:0.6rem;padding:0.4rem 0;border-bottom:1px solid var(--border)">
        <div style="flex:1;font-size:0.82rem;color:var(--fg)">${{reason}}</div>
        <div style="font-family:'JetBrains Mono',monospace;font-size:0.78rem;color:#ef4444;white-space:nowrap">
          ${{n}} &nbsp;<span style="color:var(--muted)">(${{pct}}%)</span>
        </div>
      </div>`;
    }}).join('') || '<div style="color:var(--muted);font-size:0.82rem">No cancelled mailboxes visible.</div>';
}}

function applyFilters() {{
  const search = document.getElementById('searchBox').value.toLowerCase();
  const rows   = document.querySelectorAll('#tableBody tr');
  let visible  = 0;

  rows.forEach(row => {{
    const rowStatus = (row.dataset.status || '').toLowerCase();
    const rowScope  = (row.dataset.scope  || '').toLowerCase();
    const rowServer = (row.dataset.server || '').toLowerCase();
    const rowText   = row.textContent.toLowerCase();

    const rowStaging= (row.dataset.staging || 'false');
    const matchStatus = state.status === 'all' || rowStatus.includes(state.status);
    const matchScope  = state.scope  === 'all' || rowScope  === state.scope;
    const matchServer = state.server === 'all' || rowServer === state.server;
    const matchDest   = state.dest   === 'all' ||
                        (state.dest === 'staging'    && rowStaging === 'true') ||
                        (state.dest === 'production' && rowStaging === 'false');
    const matchSearch = !search || rowText.includes(search);

    const show = matchStatus && matchScope && matchServer && matchDest && matchSearch;
    row.style.display = show ? '' : 'none';
    if (show) visible++;
  }});

  document.getElementById('noResults').style.display = visible === 0 ? 'block' : 'none';
  // Refresh cancel panel if it's open
  if (state.status === 'cancelled') toggleCancelPanel(true);
  updateChips();
}}

function updateChips() {{
  const bar        = document.getElementById('activeFiltersBar');
  const chipStatus = document.getElementById('chipStatus');
  const chipScope  = document.getElementById('chipScope');
  const chipServer = document.getElementById('chipServer');
  const chipDest   = document.getElementById('chipDest');

  const statusLabels = {{
    all:'', completed:'Status: Completed', failed:'Status: Failed',
    partial:'Status: Partial', 'in progress':'Status: In Progress', 'in progress':'Status: In Progress (actively migrating)', 'not started':'Status: Not Started'
  }};
  const scopeLabels = {{
    all:'', full:'Scope: Full History', 'date-bounded':'Scope: Date-Bounded',
    'no-mail':'Scope: No Mail', unknown:'Scope: Unknown'
  }};

  chipStatus.textContent = statusLabels[state.status] || '';
  chipScope.textContent  = scopeLabels[state.scope]   || '';
  chipServer.textContent = state.server !== 'all' ? `Server: ${{state.server.toUpperCase()}}` : '';
  chipDest.textContent   = state.dest === 'staging' ? 'Dest: Staging' : state.dest === 'production' ? 'Dest: Production' : '';

  chipStatus.style.display = state.status !== 'all' ? '' : 'none';
  chipScope.style.display  = state.scope  !== 'all' ? '' : 'none';
  chipServer.style.display = state.server !== 'all' ? '' : 'none';
  chipDest.style.display   = state.dest   !== 'all' ? '' : 'none';

  const anyActive = state.status !== 'all' || state.scope !== 'all' || state.server !== 'all' || state.dest !== 'all';
  bar.classList.toggle('visible', anyActive);
}}
</script>
</body>
</html>"""

    output_path.write_text(html, encoding="utf-8")
    print(f"\nDashboard saved to: {output_path}")


# ---------------------------------------------
# Main
# ---------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Sharegate Migration Dashboard Analyzer")
    parser.add_argument("--folder", default=".", help="Folder with Sharegate ZIP files")
    parser.add_argument(
        "--overrides", default=None,
        help="Path to manual live-state Excel (ShareGate-Copying_and_Not_Started.xlsx). "
             "Overrides ZIP-derived status for Copying and Not Started mailboxes."
    )
    parser.add_argument("--output", default="migration_dashboard.html", help="Output HTML filename")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    args = parser.parse_args()

    folder = Path(args.folder)
    if not folder.exists():
        print(f"ERROR: Folder not found: {folder}"); sys.exit(1)

    zip_files = list(folder.rglob("*.zip"))
    if not zip_files:
        print(f"No ZIP files found in: {folder.resolve()}"); sys.exit(1)

    print(f"Found {len(zip_files)} ZIP file(s) in {folder.resolve()} (searched subfolders)\n")

    raw = []
    for zp in sorted(zip_files):
        result = process_zip(zp)
        if result:
            raw.extend(result)

    if not raw:
        print("No valid migration data found."); sys.exit(1)

    print(f"\nRaw records before dedup: {len(raw)}")
    latest, superseded = deduplicate(raw)

    if superseded:
        rc = len(set(r["source_email"] for r in superseded))
        print(f"Deduplicated: {len(superseded)} superseded run(s) across {rc} mailbox(es)")

    print(f"Unique mailboxes (latest runs): {len(latest)}\n")

    # Apply manual live-state overrides (Copying / Not Started)
    if getattr(args, 'overrides', None):
        overrides = load_overrides(args.overrides)
        if overrides:
            latest = apply_overrides(latest, overrides)
            n_copy = sum(1 for r in latest if r["status"] == "In Progress")
            n_ns   = sum(1 for r in latest if r["status"] == "Not Started")
            print(f"Overrides applied: {len(overrides)} entries -> "
                  f"{n_copy} In Progress, {n_ns} Not Started\n")

    build_html(latest, superseded, Path(args.output))

    total     = len(latest)
    bc        = Counter(r["scope_bucket"] for r in latest)

    print(f"""
+----------------------------------------------------+
|         MIGRATION SUMMARY (deduped)                |
+----------------------------------------------------+
| Unique mailboxes  : {total:<31}|
| Completed         : {sum(1 for r in latest if r['status']=='Completed'):<5} ({sum(1 for r in latest if r['status']=='Completed')/total*100:.1f}%)                     |
| Failed            : {sum(1 for r in latest if r['status']=='Failed'):<5} ({sum(1 for r in latest if r['status']=='Failed')/total*100:.1f}%)                     |
| Partial           : {sum(1 for r in latest if r['status']=='Partial'):<5} ({sum(1 for r in latest if r['status']=='Partial')/total*100:.1f}%)                     |
| In Progress       : {sum(1 for r in latest if r['status']=='In Progress'):<5} ({sum(1 for r in latest if r['status']=='In Progress')/total*100:.1f}%)                     |
| Re-migrated       : {len(set(r['source_email'] for r in superseded)):<31}|
+----------------------------------------------------+
| SCOPE BREAKDOWN (deduped)                          |
| Full history      : {bc.get('full',0):<31}|
| Date-bounded      : {bc.get('date-bounded',0):<31}|
| Mail not copied   : {bc.get('no-mail',0):<31}|
| Scope unknown     : {bc.get('unknown',0):<31}|
+----------------------------------------------------+
""")

if __name__ == "__main__":
    main()