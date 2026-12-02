#!/usr/bin/env python3
"""
SLA Report Bot v2
=================
Give it any ticket / complaint / work-order / incident file (CSV, TSV, TXT, XLSX, XLSM, XLS),
however messy. It:
  1. CLEANS the file: finds the real header row under title rows, unmerges merged cells,
     removes blank / repeated-header / total / note rows and exact duplicates, strips junk
     characters, turns "N/A", "-", "#VALUE!" etc. into blanks, and merges spelling variants
     ("plumbing", "PLUMBING ", "Plumbing." -> one value). Every change is logged.
  2. READS dates in any form: real Excel dates, Excel serial numbers, dd/mm/yyyy, mm/dd/yyyy,
     ISO, "25th Nov 2026 at 10.30 am", Unix timestamps, separate date + time columns.
  3. SCORES every ticket against the rulebook (sla_rules.json): priority from a priority column,
     an ITIL impact x urgency matrix, or category/keyword rules; resolution and response SLAs;
     calendar, business-day or business-hour clocks; on-hold pauses.
  4. EXPLAINS what happened and why: drivers of breaches (which category / site / assignee /
     weekday produces more breaches than expected), Pareto, trend, backlog flow, near misses.
  5. WRITES an Excel report with a live dashboard, plus a Power BI kit (star-schema CSVs,
     DAX measures, Power Query script, theme, build guide).

Usage:
    python sla_bot.py <input file> [--rules sla_rules.json] [--out report.xlsx] [--as-of 2026-11-25] [--no-powerbi]
Or on Windows: drag one or more files onto SLA_Bot.bat
"""
import argparse
import csv
import datetime as dt
import io
import json
import math
import os
import re
import sys
import warnings
from collections import Counter

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")

VERSION = "2.0"
PRIOS = ["Critical", "High", "Medium", "Low"]
PRIO_ORDER = {p: i + 1 for i, p in enumerate(PRIOS)}
WEEKDAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

# ============================================================================ text helpers
NULL_TOKENS = {"", "na", "n a", "nan", "null", "none", "nil", "nat", "not available", "not applicable",
               "missing", "tbd", "tba", "blank", "empty", "undefined"}
EXCEL_ERR = re.compile(r"^#(N/A|VALUE!|REF!|DIV/0!|NAME\?|NULL!|NUM!|GETTING_DATA|SPILL!|CALC!)$", re.I)
JUNK_CHARS = re.compile(r"[​-‏  ﻿\x00-\x08\x0b-\x1f\x7f]")


def norm(s):
    return re.sub(r"[^a-z0-9]+", " ", str(s).lower()).strip()


def isnull(v):
    if v is None:
        return True
    if isinstance(v, str):
        return False
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def clean_text(v):
    """Trim, remove invisible characters, turn null-like tokens into None. Non-strings pass through."""
    if isnull(v):
        return None
    if not isinstance(v, str):
        return v
    s = v.replace("\xa0", " ").replace("\t", " ").replace("\r", " ").replace("\n", " ")
    s = JUNK_CHARS.sub("", s)
    s = re.sub(r"\s+", " ", s).strip()
    if len(s) >= 2 and s[0] == s[-1] and s[0] in "'\"`":
        s = s[1:-1].strip()
    if norm(s) in NULL_TOKENS or EXCEL_ERR.match(s):
        return None
    return s


def word_in(word, text):
    """Whole-word match with a simple negation guard ('not urgent' does not match 'urgent')."""
    m = re.search(rf"(^| ){re.escape(word)}( |$)", text)
    if not m:
        return False
    before = text[:m.start() + len(m.group(1))].split()
    return not (before and before[-1] in ("not", "non", "no", "never", "un"))


# ============================================================================ column roles
SYNONYMS = {
    "created_time": ["created time", "time created", "open time", "opened time", "time opened", "raised time",
                     "time raised", "reported time", "time reported", "logged time", "time logged", "start time"],
    "closed_time": ["closed time", "time closed", "resolved time", "time resolved", "completed time",
                    "completion time", "end time", "finish time"],
    "created": ["created date", "created at", "created on", "creation date", "created", "date created", "date opened",
                "opened date", "open date", "opened on", "opened", "date raised", "raised date", "raised on", "raised",
                "reported date", "reported on", "date reported", "reported", "date logged", "logged date", "logged on",
                "logged", "submitted date", "submitted on", "submitted", "request date", "requested on", "date received",
                "received date", "received on", "complaint date", "incident date", "ticket date", "start date", "date"],
    "closed": ["closed date", "closed at", "closed on", "date closed", "closed", "resolved date", "resolved at",
               "resolved on", "date resolved", "resolved", "resolution date", "completed date", "completed on",
               "date completed", "completion date", "completed", "end date", "finish date", "fixed date", "fixed on",
               "date fixed", "closure date", "rectified on", "rectified date", "attended and closed"],
    "responded": ["first response date", "first response", "first responded", "responded at", "responded on",
                  "response date", "response time", "acknowledged at", "acknowledged on", "acknowledged date",
                  "acknowledged", "ack date", "ack time", "first contact", "attended at", "attended on",
                  "attended date", "attended", "first action"],
    "id": ["ticket id", "ticket no", "ticket number", "ticket ref", "unique key", "sr number", "service request",
           "request id", "request no", "case id", "case number", "incident id", "incident number", "complaint id",
           "complaint no", "complaint number", "work order", "wo number", "wo no", "job no", "job id", "ticket",
           "incident", "id", "number", "ref", "reference", "key", "sl no", "s no", "sr no", "serial no"],
    "status": ["ticket status", "current status", "incident status", "complaint status", "status", "state", "stage"],
    "priority": ["priority", "severity", "sla priority", "criticality", "priority level", "sev"],
    "impact": ["impact", "business impact", "impact level"],
    "urgency": ["urgency", "urgency level"],
    "category": ["complaint type", "issue type", "problem type", "request type", "incident type", "ticket type",
                 "category", "main category", "sub category", "subcategory", "type", "service", "trade",
                 "department", "issue", "problem", "nature of complaint", "complaint category"],
    "location": ["building", "site", "incident address", "address", "location", "block", "facility", "campus",
                 "area", "zone", "room", "branch", "floor", "city", "borough", "region", "store", "plant", "wing"],
    "assignee": ["assigned vendor", "assigned to", "assignee", "assigned group", "assignment group", "vendor",
                 "contractor", "technician", "engineer", "owner", "team", "agency name", "agency", "resolver group",
                 "handled by", "attended by", "resolved by", "staff", "supervisor"],
    "paused": ["on hold hours", "on hold time", "hold time", "hold hours", "hold duration", "paused hours",
               "paused time", "pause duration", "pending time", "time on hold", "clock stopped hours",
               "waiting time hours"],
    "reopened": ["reopen count", "reopened count", "times reopened", "reopened", "reopen", "re opened"],
    "description": ["description", "problem description", "issue description", "complaint description", "details",
                    "summary", "subject", "short description", "remarks", "comments", "descriptor", "title", "notes"],
}
ROLE_ORDER = ["created_time", "closed_time", "created", "closed", "responded", "id", "status", "priority", "impact",
              "urgency", "category", "location", "assignee", "paused", "reopened", "description"]
NEGATIVE = {
    "created": ["closed", "resolved", "completed", "due", "target", "response", "responded", "acknowledged",
                "updated", "modified", "resolution", "end", "finish", "expected", "planned", "time"],
    "closed": ["due", "target", "expected", "planned", "sla", "promise", "time"],
    "responded": ["due", "target", "sla", "hours", "mins", "minutes"],
    "id": ["phone", "mobile", "contact", "zip", "pin", "postal", "bbl", "bin", "coordinate", "latitude", "longitude",
           "employee", "parent"],
    "location": ["coordinate", "latitude", "longitude", "lat", "lon", "zip", "postal", "pin", "x", "y"],
    "category": ["sla", "priority"],
    "description": ["status", "resolution"],
}
DATE_ROLES = {"created", "closed", "responded"}
TIME_ROLES = {"created_time", "closed_time"}
TEXT_ROLES = {"status", "priority", "impact", "urgency", "category", "location", "assignee", "description"}
ALL_SYNS = {norm(s) for v in SYNONYMS.values() for s in v}

BUILTIN_PRIORITY_ALIASES = {
    "Critical": ["critical", "p1", "p0", "1", "0", "urgent", "emergency", "sev1", "sev 1", "s1", "severity 1",
                 "very high", "immediate", "blocker", "highest", "top", "crit"],
    "High": ["high", "p2", "2", "major", "sev2", "sev 2", "s2", "severity 2", "important", "hi"],
    "Medium": ["medium", "p3", "3", "normal", "moderate", "sev3", "sev 3", "s3", "severity 3", "standard", "med",
               "routine", "average"],
    "Low": ["low", "p4", "4", "p5", "5", "minor", "trivial", "sev4", "sev 4", "s4", "severity 4", "planning",
            "lowest", "cosmetic", "lo"],
}
LEVEL_ALIASES = {  # impact / urgency levels
    "High": ["high", "1", "critical", "extensive", "widespread", "major", "enterprise", "h", "very high", "severe"],
    "Medium": ["medium", "2", "moderate", "significant", "large", "m", "med", "department"],
    "Low": ["low", "3", "4", "minor", "localized", "localised", "individual", "l", "single user", "user"],
}
DEFAULT_MATRIX = {  # ITIL-style impact x urgency -> priority
    "High|High": "Critical", "High|Medium": "High", "Medium|High": "High",
    "High|Low": "Medium", "Medium|Medium": "Medium", "Low|High": "Medium",
    "Medium|Low": "Low", "Low|Medium": "Low", "Low|Low": "Low",
}
DEFAULT_PAUSED = ["on hold", "hold", "pending customer", "pending user", "pending requester", "awaiting customer",
                  "awaiting user", "waiting for customer", "waiting on customer", "awaiting parts", "pending parts",
                  "pending vendor", "awaiting vendor", "deferred", "suspended", "paused"]


# ============================================================================ date parsing
ISO_RE = re.compile(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}")
DMY_RE = re.compile(r"^\s*(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})")
AMPM_RE = re.compile(r"\d\s*([ap])m\b", re.I)
TIME_RE = re.compile(r"^(\d{1,2})[:.](\d{2})(?:[:.](\d{2}))?\s*([ap]\.?m\.?)?$", re.I)


def _num_to_ts(x):
    try:
        x = float(x)
    except (TypeError, ValueError):
        return pd.NaT
    if math.isnan(x):
        return pd.NaT
    if 20000 <= x <= 80000:  # Excel serial date (1954 - 2119)
        return pd.Timestamp("1899-12-30") + pd.to_timedelta(round(x * 86400), unit="s")
    if 19000101 <= x <= 21001231 and x.is_integer():  # yyyymmdd
        try:
            return pd.to_datetime(str(int(x)), format="%Y%m%d")
        except (ValueError, TypeError):
            return pd.NaT
    if 9.0e8 <= x < 4.2e9:  # Unix seconds
        return pd.Timestamp(x, unit="s")
    if 9.0e11 <= x < 4.2e12:  # Unix milliseconds
        return pd.Timestamp(x, unit="ms")
    return pd.NaT


def _tidy_date_text(s):
    s = re.sub(r"(?<=\d)(st|nd|rd|th)\b", "", s, flags=re.I)
    s = re.sub(r"\b(at|on|hrs?|hours|IST|approx)\b\.?", " ", s, flags=re.I)
    s = re.sub(r"^(\d{1,2})\.(\d{1,2})\.(\d{2,4})", r"\1/\2/\3", s)
    s = re.sub(r"(\d{1,2})\.(\d{2})(?=\s*[ap]\.?m\b)", r"\1:\2", s, flags=re.I)
    s = re.sub(r"\b([ap])\.m\.?", r"\1m", s, flags=re.I)
    return re.sub(r"\s+", " ", s).strip(" ,;-")


def _valid(ts):
    if ts is pd.NaT or pd.isna(ts):
        return pd.NaT
    if getattr(ts, "tzinfo", None) is not None:
        ts = ts.tz_localize(None)
    return ts if 1990 <= ts.year <= 2100 else pd.NaT


def parse_one(v, day_first):
    if isnull(v):
        return pd.NaT
    if isinstance(v, pd.Timestamp):
        return _valid(v)
    if isinstance(v, dt.datetime):
        return _valid(pd.Timestamp(v))
    if isinstance(v, dt.date):
        return _valid(pd.Timestamp(v))
    if isinstance(v, dt.time):
        return pd.NaT
    if isinstance(v, (bool, np.bool_)):
        return pd.NaT
    if isinstance(v, (int, float, np.integer, np.floating)):
        return _valid(_num_to_ts(v))
    s = str(v).strip()
    if re.fullmatch(r"\d+(\.\d+)?", s):
        return _valid(_num_to_ts(s))
    s = _tidy_date_text(s)
    if not s or not re.search(r"\d", s):
        return pd.NaT
    try:
        if ISO_RE.match(s):
            return _valid(pd.to_datetime(s, yearfirst=True, dayfirst=False))
        return _valid(pd.to_datetime(s, dayfirst=day_first))
    except (ValueError, TypeError, OverflowError):
        return pd.NaT


def date_votes(series):
    """Count unambiguous day-first vs month-first strings (e.g. 25/11 vs 11/25)."""
    d = m = 0
    for v in series.dropna():
        if not isinstance(v, str):
            continue
        mt = DMY_RE.match(v)
        if mt:
            a, b = int(mt.group(1)), int(mt.group(2))
            if a > 12 >= b:
                d += 1
            elif b > 12 >= a:
                m += 1
    return d, m


def parse_dates(series, day_first):
    """Parse a whole column. Returns (Timestamp series, counts of each source kind)."""
    kinds = Counter()
    vals = series.tolist()
    out = [pd.NaT] * len(vals)
    str_idx = {}
    for i, v in enumerate(vals):
        if isnull(v):
            kinds["blank"] += 1
            continue
        if isinstance(v, (pd.Timestamp, dt.datetime, dt.date)) and not isinstance(v, dt.time):
            out[i] = parse_one(v, day_first); kinds["real date"] += 1
        elif isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, (bool, np.bool_)):
            out[i] = parse_one(v, day_first); kinds["number (serial/epoch)"] += 1
        else:
            s = str(v).strip()
            if re.fullmatch(r"\d+(\.\d+)?", s):
                out[i] = parse_one(s, day_first); kinds["number (serial/epoch)"] += 1
            else:
                str_idx.setdefault(s, []).append(i); kinds["text"] += 1
    if str_idx:
        uniq = list(str_idx)
        tidy = [_tidy_date_text(u) for u in uniq]
        res = {}
        iso = [t for t in tidy if ISO_RE.match(t)]
        other = [t for t in tidy if not ISO_RE.match(t)]
        for group, dfirst in ((iso, False), (other, day_first)):
            if not group:
                continue
            try:  # fast vectorised pass (pandas infers one format); failures retried one by one
                fast = pd.to_datetime(pd.Series(group, dtype=object), errors="coerce", dayfirst=dfirst)
                for t, ts in zip(group, fast):
                    ts = _valid(ts)
                    ap = AMPM_RE.search(t)  # pandas' inferred format can ignore am/pm: verify, else re-parse
                    if ap is not None and not pd.isna(ts) and ((ap.group(1).lower() == "a") != (ts.hour < 12)):
                        ts = pd.NaT
                    res[t] = ts
            except Exception:
                pass
        for u, t in zip(uniq, tidy):
            ts = res.get(t, pd.NaT)
            if pd.isna(ts):
                ts = parse_one(u, day_first)
            for i in str_idx[u]:
                out[i] = ts
    s = pd.Series(pd.to_datetime(pd.Series(out, dtype=object), errors="coerce").values, index=series.index)
    kinds["unreadable"] = int(s.isna().sum() - kinds["blank"])
    return s, kinds


def to_timedelta(v):
    if isnull(v):
        return None
    if isinstance(v, dt.time):
        return pd.Timedelta(hours=v.hour, minutes=v.minute, seconds=v.second)
    if isinstance(v, (pd.Timestamp, dt.datetime)):
        return pd.Timedelta(hours=v.hour, minutes=v.minute, seconds=v.second)
    if isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool):
        return pd.Timedelta(days=float(v)) if 0 <= float(v) < 1 else None
    s = str(v).strip()
    m = TIME_RE.match(s)
    if not m:
        return None
    h, mi, se = int(m.group(1)), int(m.group(2)), int(m.group(3) or 0)
    ap = (m.group(4) or "").lower().replace(".", "")
    if ap == "pm" and h < 12:
        h += 12
    if ap == "am" and h == 12:
        h = 0
    if h > 23 or mi > 59:
        return None
    return pd.Timedelta(hours=h, minutes=mi, seconds=se)


# ============================================================================ loading
def _read_text_rows(path, log):
    raw = open(path, "rb").read()
    text, enc_used = None, None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc); enc_used = enc
            break
        except UnicodeDecodeError:
            continue
    lines = [ln for ln in text[:200000].splitlines() if ln.strip()][:200]
    best, best_score = ",", (-1, -1)
    for d in [",", ";", "\t", "|"]:
        try:
            counts = [len(r) for r in csv.reader(lines, delimiter=d)]
        except csv.Error:
            continue
        if not counts:
            continue
        mc, freq = Counter(counts).most_common(1)[0]
        score = (freq if mc > 1 else 0, mc)
        if score > best_score:
            best, best_score = d, score
    rows = [r for r in csv.reader(io.StringIO(text), delimiter=best)]
    log.append(("Load", "Text file read", len(rows),
                f"encoding {enc_used}, delimiter {'TAB' if best == chr(9) else repr(best)}"))
    return {"(text file)": (rows, 0, "visible")}


def _read_excel_sheets(path, log):
    ext = os.path.splitext(path)[1].lower()
    sheets = {}
    if ext in (".xlsx", ".xlsm"):
        big = os.path.getsize(path) > 40 * 1024 * 1024
        wb = load_workbook(path, data_only=True, read_only=big)
        for ws in wb.worksheets:
            nfill = 0
            if not big:
                for mr in list(ws.merged_cells.ranges):
                    v = ws.cell(mr.min_row, mr.min_col).value
                    ws.unmerge_cells(str(mr))
                    for r in range(mr.min_row, mr.max_row + 1):
                        for c in range(mr.min_col, mr.max_col + 1):
                            ws.cell(r, c).value = v
                    nfill += 1
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            sheets[ws.title] = (rows, nfill, getattr(ws, "sheet_state", "visible"))
    else:
        book = pd.read_excel(path, sheet_name=None, header=None)
        for name, d in book.items():
            d = d.astype(object).where(d.notna(), None)
            sheets[name] = (d.values.tolist(), 0, "visible")
    return sheets


def _header_score(row):
    cells = [clean_text(c) if isinstance(c, str) else c for c in row]
    strs = [norm(c) for c in cells if isinstance(c, str) and norm(c)]
    if len(set(strs)) < 2:
        return -1
    nonstr = sum(1 for c in cells if not isnull(c) and not isinstance(c, str))
    hits = 0.0
    for h in set(strs):
        if h in ALL_SYNS:
            hits += 3
        elif len(h) <= 40 and any(re.search(rf"(^| ){re.escape(s)}( |$)", h) for s in ALL_SYNS if len(s) > 3):
            hits += 1.5
    numeric_like = sum(1 for h in strs if re.fullmatch(r"[\d ]+", h))
    long_text = sum(1 for h in strs if len(h) > 60)
    return hits + 0.3 * len(set(strs)) - nonstr - numeric_like - long_text


def _rows_to_frame(rows, log, sheet):
    rows = [list(r) for r in rows]
    if not rows:
        return None, None
    look = min(len(rows), 40)
    scores = [_header_score(rows[i]) for i in range(look)]
    h = int(np.argmax(scores)) if scores and max(scores) >= 3 else next(
        (i for i, r in enumerate(rows) if sum(not isnull(c) for c in r) >= 2), 0)
    width = max([len(r) for r in rows[h:h + 5000]] or [0])
    hdr = rows[h] + [None] * (width - len(rows[h]))
    names, seen = [], Counter()
    for j, v in enumerate(hdr):
        if isinstance(v, (dt.datetime, dt.date)):
            v = v.strftime("%Y-%m-%d")
        nm = clean_text(str(v)) if not isnull(v) else None
        nm = nm or f"Column {j + 1}"
        seen[nm] += 1
        names.append(nm if seen[nm] == 1 else f"{nm} ({seen[nm]})")
    data = [r + [None] * (width - len(r)) for r in rows[h + 1:]]
    df = pd.DataFrame(data, columns=names, dtype=object)
    df.insert(0, "__src_row", np.arange(h + 2, h + 2 + len(df)))
    if h > 0:
        log.append(("Load", "Title / junk rows above the header skipped", h, f"sheet '{sheet}': header found on row {h + 1}"))
    return df, h


def load_any(path, log):
    ext = os.path.splitext(path)[1].lower()
    sheets = _read_excel_sheets(path, log) if ext in (".xlsx", ".xlsm", ".xls") else _read_text_rows(path, log)
    cands = []
    for name, (rows, nfill, state) in sheets.items():
        df, h = _rows_to_frame(rows, log=[], sheet=name)
        if df is None or df.empty:
            continue
        hdrs = [norm(c) for c in df.columns[1:]]
        has_date = any(any(word_in(norm(s), h_) for s in SYNONYMS["created"]) for h_ in hdrs)
        filled = df.iloc[:, 1:].notna().sum(axis=1)
        n_rows = int((filled >= 2).sum())
        cands.append(((has_date, state == "visible", n_rows), name, nfill))
    if not cands:
        raise SystemExit("The file has no readable table.")
    cands.sort(reverse=True)
    (_, _, _), name, nfill = cands[0]
    df, h = _rows_to_frame(sheets[name][0], log, name)
    if len(sheets) > 1:
        others = [c[1] for c in cands[1:]]
        log.append(("Load", "Sheet chosen", 1, f"'{name}' (other sheets ignored: {', '.join(map(str, others)) or '-'})"))
    if nfill:
        log.append(("Load", "Merged cell ranges un-merged and filled", nfill, f"sheet '{name}'"))
    return df, (name if ext in (".xlsx", ".xlsm", ".xls") else None)


# ============================================================================ cleaning
TOTAL_RE = re.compile(r"^(grand |sub ?)?totals?( of| for| tickets| complaints| count| rows)?$|^(sum|count|average|avg|overall|summary)$")


def clean_frame(df, log, removed):
    data_cols = [c for c in df.columns if c != "__src_row"]
    n_trim = n_null = 0
    for c in data_cols:
        col = df[c]
        was_str = col.map(lambda v: isinstance(v, str))
        new = col.map(clean_text)
        if was_str.any():
            became_null = was_str & new.map(isnull)
            changed = was_str & ~became_null & (new.astype(str) != col.astype(str))
            n_null += int(became_null.sum()); n_trim += int(changed.sum())
        df[c] = new
    if n_trim:
        log.append(("Clean", "Text cells trimmed (extra spaces, line breaks, invisible characters, quotes)", n_trim, ""))
    if n_null:
        log.append(("Clean", "Placeholder values turned into blanks (N/A, -, null, Excel error codes, ...)", n_null, ""))

    empty_auto = [c for c in data_cols if df[c].map(isnull).all() and re.fullmatch(r"Column \d+", c)]
    if empty_auto:
        df = df.drop(columns=empty_auto)
        log.append(("Clean", "Empty unnamed columns removed", len(empty_auto), ", ".join(empty_auto[:10])))
    data_cols = [c for c in df.columns if c != "__src_row"]
    empty_named = [c for c in data_cols if df[c].map(isnull).all()]
    if empty_named:
        log.append(("Clean", "Columns that are completely empty (kept)", len(empty_named), ", ".join(empty_named[:10])))

    def drop(mask, reason):
        nonlocal df
        if mask.any():
            for _, r in df[mask].iterrows():
                vals = [str(r[c]) for c in data_cols if not isnull(r[c])][:4]
                removed.append((int(r["__src_row"]), reason, " | ".join(vals)[:120]))
            log.append(("Clean", reason, int(mask.sum()), ""))
            df = df[~mask]

    nn = df[data_cols].notna().sum(axis=1) if data_cols else pd.Series(0, index=df.index)
    nn = df[data_cols].apply(lambda r: sum(not isnull(v) for v in r), axis=1) if len(df) else nn
    drop(nn == 0, "Blank rows removed")
    nn = nn.loc[df.index]
    hdr_norm = {c: norm(c) for c in data_cols}

    def is_header_repeat(r):
        vals = [(c, r[c]) for c in data_cols if not isnull(r[c])]
        if len(vals) < 2:
            return False
        return sum(1 for c, v in vals if isinstance(v, str) and norm(v) == hdr_norm[c]) >= 0.6 * len(vals)

    if len(df):
        drop(df.apply(is_header_repeat, axis=1), "Repeated header rows removed")

    def is_total(r):
        firsts = [v for v in (r[c] for c in data_cols) if not isnull(v)][:2]
        return any(isinstance(v, str) and TOTAL_RE.match(norm(v).rstrip(" ")) for v in firsts)

    if len(df):
        drop(df.apply(is_total, axis=1), "Total / summary rows removed")
    if len(df) and len(data_cols) >= 4:
        nn = df[data_cols].apply(lambda r: sum(not isnull(v) for v in r), axis=1)
        if nn.median() >= 4:
            drop(nn <= 1, "Stray note rows removed (only one cell filled)")
    if len(df):
        key = df[data_cols].astype(str)
        drop(key.duplicated(keep="first"), "Exact duplicate rows removed (identical in every column)")
    return df


def canonicalise(series, label, log):
    """Merge spelling variants of the same value; keep the most common spelling."""
    s = series.map(lambda v: v if isnull(v) else (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)))
    keys = s.map(lambda v: None if isnull(v) else re.sub(r"[^a-z0-9]+", "", v.lower()))
    groups = {}
    for v, k in zip(s, keys):
        if k:
            groups.setdefault(k, Counter())[v] += 1
    mapping, merged, examples = {}, 0, []
    for k, cnt in groups.items():
        best = sorted(cnt.items(), key=lambda kv: (-kv[1], kv[0] != kv[0].strip(), kv[0]))[0][0]
        for v, n in cnt.items():
            mapping[v] = best
            if v != best:
                merged += n
                if len(examples) < 4:
                    examples.append(f"'{v}' -> '{best}'")
    if merged:
        log.append(("Clean", f"{label}: spelling / case variants merged", merged, "; ".join(examples)))
    return s.map(lambda v: mapping.get(v, v) if not isnull(v) else None)


# ============================================================================ column detection
def _date_rate(col):
    s = [v for v in col.tolist() if not isnull(v)][:300]
    if not s:
        return 0.0
    ok = 0
    for v in s:
        if isinstance(v, (int, float, np.integer, np.floating)) and not (20000 <= float(v) <= 80000 or float(v) > 9e8):
            continue
        if not pd.isna(parse_one(v, True)):
            ok += 1
    return ok / len(s)


def _time_rate(col):
    s = [v for v in col.tolist() if not isnull(v)][:300]
    return sum(to_timedelta(v) is not None for v in s) / len(s) if s else 0.0


def _looks_like_coords(col):
    v = [str(x) for x in col.tolist() if not isnull(x)][:200]
    if not v:
        return False
    pat = re.compile(r"^\(?\s*-?\d{1,3}\.\d+\s*,\s*-?\d{1,3}\.\d+\s*\)?$|^\{|POINT\s*\(")
    return sum(bool(pat.search(x)) for x in v) / len(v) > 0.5


def detect_columns(df, overrides):
    found, logd, used = {}, {}, set()
    headers = {c: norm(c) for c in df.columns if c != "__src_row"}
    for role in ROLE_ORDER:
        want = (overrides or {}).get(role, "")
        if want:
            if want in df.columns:
                found[role] = want; used.add(want); logd[role] = f"'{want}' (set in rules file)"
            else:
                logd[role] = f"'{want}' set in rules file but NOT in the data"
            continue
        best = None
        for c, h in headers.items():
            if c in used or not h:
                continue
            if any(word_in(n, h) for n in NEGATIVE.get(role, [])) and h not in {norm(s) for s in SYNONYMS[role]}:
                continue
            for i, syn in enumerate(SYNONYMS[role]):
                sn = norm(syn)
                score = (3, -i) if h == sn else ((2, -i) if re.search(rf"(^| ){re.escape(sn)}( |$)", h) else None)
                if score is None:
                    continue
                col = df[c]
                nonnull = [v for v in col.tolist() if not isnull(v)]
                if not nonnull:
                    break
                if role in DATE_ROLES and _date_rate(col) < 0.5:
                    break
                if role in TIME_ROLES and _time_rate(col) < 0.6:
                    break
                if role in TEXT_ROLES and _looks_like_coords(col):
                    break
                if role == "location" and all(isinstance(v, (int, float)) for v in nonnull[:200]):
                    break
                if role == "paused" and sum(isinstance(v, (int, float)) or re.fullmatch(r"\d+(\.\d+)?", str(v)) is not None
                                            for v in nonnull[:200]) < 0.8 * min(len(nonnull), 200):
                    break
                if best is None or score > best[0]:
                    best = (score, c)
                break
        if best:
            found[role] = best[1]; used.add(best[1]); logd[role] = f"'{best[1]}' (auto-detected)"
        else:
            logd[role] = "not found"
    if "created" not in found:
        for c in headers:
            if c not in used and _date_rate(df[c]) > 0.8:
                found["created"] = c; used.add(c); logd["created"] = f"'{c}' (first date-like column)"
                break
    return found, logd


# ============================================================================ rules
def load_rules(path):
    here = os.path.dirname(os.path.abspath(__file__))
    path = path or os.path.join(here, "sla_rules.json")
    with open(path, encoding="utf-8") as fh:
        return json.load(fh), path


def priority_parser(alias_map, words_first=True):
    alias = {}
    for p, vals in alias_map.items():
        if p.startswith("_"):
            continue
        for v in vals:
            alias[norm(v)] = p
        alias[norm(p)] = p
    words = sorted([k for k in alias if not re.fullmatch(r"\d+", k)], key=len, reverse=True)
    digits = sorted([k for k in alias if re.fullmatch(r"\d+", k)])

    def parse(v):
        if isnull(v):
            return None
        if isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool):
            v = str(int(v)) if float(v).is_integer() else str(v)
        k = norm(v)
        if not k:
            return None
        if k in alias:
            return alias[k]
        for w in words:
            if word_in(w, k):
                return alias[w]
        m = re.search(r"(?:^| )(?:p|s|sev|priority|level|l) ?(\d)(?: |$)", k)
        if m and m.group(1) in alias:
            return alias[m.group(1)]
        for d in digits:
            if word_in(d, k):
                return alias[d]
        return None
    return parse


# ============================================================================ clock
def make_clock(rules):
    clock = rules.get("clock", {})
    mode = clock.get("mode", "calendar")
    if mode == "business":
        mode = "business_days"
    weekend = set(clock.get("weekend_days", ["Sat", "Sun"]))
    wm = [0 if d in weekend else 1 for d in WEEKDAYS]
    hol = np.array([np.datetime64(h) for h in clock.get("holidays", [])], dtype="datetime64[D]")

    def hm(s, default):
        try:
            h, m = str(s or default).split(":")
            return int(h) + int(m) / 60
        except ValueError:
            h, m = default.split(":")
            return int(h) + int(m) / 60
    ws_h, we_h = hm(clock.get("work_start"), "09:00"), hm(clock.get("work_end"), "18:00")
    if we_h <= ws_h:
        ws_h, we_h = 9.0, 18.0
    hpd = we_h - ws_h
    ws_td, we_td = pd.Timedelta(hours=ws_h), pd.Timedelta(hours=we_h)
    one = pd.Timedelta(days=1)

    def is_bd(day):
        return bool(np.is_busday(np.datetime64(day.date()), weekmask=wm, holidays=hol))

    if mode == "business_hours":
        def overlap(day, s, e):
            if not is_bd(day):
                return 0.0
            lo, hi = max(s, day + ws_td), min(e, day + we_td)
            return max(0.0, (hi - lo).total_seconds() / 3600)

        def elapsed(a, b):
            if pd.isna(a) or pd.isna(b):
                return np.nan
            if b <= a:
                return 0.0
            da, db = a.normalize(), b.normalize()
            if da == db:
                return overlap(da, a, b)
            mid = np.busday_count(np.datetime64((da + one).date()), np.datetime64(db.date()), weekmask=wm, holidays=hol)
            return overlap(da, a, da + one) + overlap(db, db, b) + float(mid) * hpd

        def add(a, hours):
            if pd.isna(a) or pd.isna(hours):
                return pd.NaT
            t, rem = a, hours * 3600.0
            for _ in range(4000):
                day = t.normalize()
                if is_bd(day):
                    w0, w1 = day + ws_td, day + we_td
                    t = max(t, w0)
                    if t < w1:
                        avail = (w1 - t).total_seconds()
                        if rem <= avail:
                            return t + pd.Timedelta(seconds=rem)
                        rem -= avail
                t = day + one
            return pd.NaT
        per_day, desc = hpd, (f"Business hours {ws_h:05.2f}-{we_h:05.2f}".replace(".00", ":00").replace(".50", ":30")
                              + f" ({hpd:g} h = 1 working day); weekend = {', '.join(d for d in WEEKDAYS if d in weekend)}")
    elif mode == "business_days":
        def elapsed(a, b):
            if pd.isna(a) or pd.isna(b):
                return np.nan
            return float(np.busday_count(np.datetime64(a.date()), np.datetime64(b.date()), weekmask=wm, holidays=hol)) * 24

        def add(a, hours):
            if pd.isna(a) or pd.isna(hours):
                return pd.NaT
            d = np.busday_offset(np.datetime64(a.date()), int(round(hours / 24)), roll="forward", weekmask=wm, holidays=hol)
            return pd.Timestamp(d) + (a - a.normalize())
        per_day, desc = 24.0, f"Business days only; weekend = {', '.join(d for d in WEEKDAYS if d in weekend)}"
    else:
        mode = "calendar"

        def elapsed(a, b):
            if pd.isna(a) or pd.isna(b):
                return np.nan
            return (b - a).total_seconds() / 3600

        def add(a, hours):
            return pd.NaT if pd.isna(a) or pd.isna(hours) else a + pd.Timedelta(hours=hours)
        per_day, desc = 24.0, "Calendar time (every hour counts; 24 h = 1 day)"
    if mode != "calendar":
        desc += f"; holidays = {', '.join(clock.get('holidays', [])) or 'none'}"
    return dict(mode=mode, elapsed=elapsed, add=add, per_day=per_day, desc=desc,
                weekend=[d for d in WEEKDAYS if d in weekend], holidays=clock.get("holidays", []))


# ============================================================================ summaries
def summarize(df, key=None, response=False):
    d = df[df["SLA Status"] != "Excluded"]
    s = d["SLA Status"].astype(str)
    f = pd.DataFrame({
        "Tickets": 1, "Met": (s == "Met").astype(int), "Breached": (s == "Breached").astype(int),
        "Open": s.str.startswith("Open").astype(int), "Open Overdue": (s == "Open - Overdue").astype(int),
        "Open At Risk": (s == "Open - At Risk").astype(int), "On Hold": (s == "Open - On Hold").astype(int),
        "Data Issues": (s == "Data issue").astype(int), "TAT": pd.to_numeric(d["TAT (days)"], errors="coerce"),
    }, index=d.index)
    if response:
        r = d["Response SLA"].astype(str)
        f["Resp Met"] = (r == "Met").astype(int); f["Resp Breached"] = (r == "Breached").astype(int)
    k = (pd.Series("All", index=d.index) if key is None else key.loc[d.index].fillna("(blank)").astype(str))
    g = f.groupby(k, sort=False)
    cnt = ["Tickets", "Met", "Breached", "Open", "Open Overdue", "Open At Risk", "On Hold", "Data Issues"]
    out = g[cnt + (["Resp Met", "Resp Breached"] if response else [])].sum()
    out["Closed"] = out["Met"] + out["Breached"]
    out["Compliance %"] = out["Met"] / out["Closed"].replace(0, np.nan)
    out["Avg TAT (days)"] = g["TAT"].mean()
    out["Median TAT (days)"] = g["TAT"].median()
    out["P90 TAT (days)"] = g["TAT"].quantile(0.9)
    cols = ["Tickets", "Closed", "Open", "Met", "Breached", "Compliance %", "Avg TAT (days)", "Median TAT (days)",
            "P90 TAT (days)", "Open Overdue", "Open At Risk", "On Hold", "Data Issues"]
    if response:
        out["Response Compliance %"] = out["Resp Met"] / (out["Resp Met"] + out["Resp Breached"]).replace(0, np.nan)
        cols.append("Response Compliance %")
    return out[cols]


def overall_row(df, response):
    t = summarize(df, None, response)
    if t.empty:
        z = {c: 0 for c in ["Tickets", "Closed", "Open", "Met", "Breached", "Open Overdue", "Open At Risk", "On Hold",
                            "Data Issues"]}
        z.update({"Compliance %": np.nan, "Avg TAT (days)": np.nan, "Median TAT (days)": np.nan,
                  "P90 TAT (days)": np.nan, "Response Compliance %": np.nan})
        return pd.Series(z)
    return t.iloc[0]


def drivers_table(df, dims, min_n):
    d = df[df["SLA Status"].isin(["Met", "Breached"])]
    if d.empty:
        return pd.DataFrame()
    br = (d["SLA Status"] == "Breached").astype(int)
    rate = br.mean()
    rows = []
    for dim in dims:
        if dim not in d.columns or d[dim].isna().all():
            continue
        k = d[dim].fillna("(blank)").astype(str)
        c, b = k.value_counts(), br.groupby(k).sum()
        if len(c) < 2:
            continue
        for val, n in c.items():
            if n < min_n:
                continue
            bb = int(b.get(val, 0))
            rows.append({"Dimension": dim, "Value": val, "Closed": int(n), "Breached": bb, "Breach rate": bb / n,
                         "Overall breach rate": rate, "Lift": (bb / n) / rate if rate else np.nan,
                         "Share of closed": n / len(d), "Share of breaches": bb / br.sum() if br.sum() else np.nan,
                         "Excess breaches": bb - n * rate,
                         "Z-score": (bb - n * rate) / math.sqrt(n * rate * (1 - rate)) if 0 < rate < 1 else 0.0})
    t = pd.DataFrame(rows)
    if len(t):
        t["Significant"] = np.where(t["Z-score"].abs() >= 1.96, "Yes", "No")
    return t.sort_values("Excess breaches", ascending=False).reset_index(drop=True) if len(t) else t


# ============================================================================ engine
def run(input_path, rules, as_of_cli=None, out_path=None, powerbi=True):
    t0 = dt.datetime.now()
    clog, removed, dq = [], [], []
    raw, sheet_used = load_any(input_path, clog)
    n_loaded = len(raw)
    raw = clean_frame(raw, clog, removed)
    if raw.empty:
        raise SystemExit("No data rows left after removing blank / header / total rows.")
    cols, col_log = detect_columns(raw, rules.get("columns", {}))
    if "created" not in cols:
        raise SystemExit("Could not find a 'created / opened / raised' date column. Set columns.created in sla_rules.json.")

    df = pd.DataFrame(index=raw.index)
    df["Source Row"] = raw["__src_row"].astype(int)

    # ---- ticket id
    def fmt_id(v):
        if isnull(v):
            return None
        if isinstance(v, (float, np.floating)) and float(v).is_integer():
            return str(int(v))
        return str(v).strip()
    if "id" in cols:
        ids = raw[cols["id"]].map(fmt_id)
        miss = ids.map(isnull)
        for i in df.index[miss]:
            dq.append((i, "Warning", "Ticket ID missing; row number used instead"))
        df["Ticket ID"] = [f"ROW-{r}" if m else v for v, m, r in zip(ids, miss, df["Source Row"])]
    else:
        miss = pd.Series(True, index=df.index)
        df["Ticket ID"] = [f"ROW-{r}" for r in df["Source Row"]]

    # ---- dates (one day-first decision for all date columns, from unambiguous evidence)
    setting = rules.get("date_format", {}).get("day_first", "auto")
    date_cols = [cols[r] for r in ("created", "closed", "responded") if r in cols]
    if setting in (True, False):
        day_first, df_how = bool(setting), f"day_first={setting} (set in rules file)"
    else:
        vd = vm = 0
        for c in date_cols:
            a, b = date_votes(raw[c]); vd += a; vm += b
        if vd or vm:
            day_first = vd >= vm
            df_how = (f"auto: {'day-first (dd/mm)' if day_first else 'month-first (mm/dd)'} — "
                      f"{max(vd, vm):,} unambiguous dates agree" + (f", {min(vd, vm):,} disagree" if min(vd, vm) else ""))
            if vd and vm:
                clog.append(("Dates", "File mixes dd/mm and mm/dd dates; ambiguous ones read the majority way",
                             min(vd, vm), "unambiguous minority dates are still read correctly"))
        else:
            amb = rules.get("date_format", {}).get("ambiguous_default", "day_first")
            trial = {}
            for dfst in (True, False):
                cr_, _ = parse_dates(raw[cols["created"]], dfst)
                bad = int((cr_ > pd.Timestamp.now() + pd.Timedelta(days=1)).sum())
                if "closed" in cols:
                    cl_, _ = parse_dates(raw[cols["closed"]], dfst)
                    bad += int((cl_ < cr_).sum())
                trial[dfst] = bad
            if trial[True] != trial[False]:
                day_first = trial[True] < trial[False]
                df_how = f"auto: {'day-first' if day_first else 'month-first'} (fewer impossible dates)"
            else:
                day_first = str(amb).lower().startswith("day")
                df_how = f"auto: no unambiguous dates; using ambiguous_default = {amb}"
    date_kinds = {}
    df["Created"], date_kinds["created"] = parse_dates(raw[cols["created"]], day_first)
    df["Closed"], date_kinds["closed"] = (parse_dates(raw[cols["closed"]], day_first) if "closed" in cols
                                          else (pd.Series(pd.NaT, index=df.index), Counter()))
    df["Responded"], date_kinds["responded"] = (parse_dates(raw[cols["responded"]], day_first) if "responded" in cols
                                                else (pd.Series(pd.NaT, index=df.index), Counter()))
    for role, tgt in (("created_time", "Created"), ("closed_time", "Closed")):
        if role in cols:
            td = raw[cols[role]].map(to_timedelta)
            no_time = df[tgt].notna() & (df[tgt] == df[tgt].dt.normalize())
            add = no_time & td.map(lambda x: x is not None)
            df.loc[add, tgt] = df.loc[add, tgt] + pd.to_timedelta(td[add].tolist())
            clog.append(("Dates", f"Separate time column '{cols[role]}' combined into {tgt.lower()} date", int(add.sum()), ""))
    for role, kinds in date_kinds.items():
        k = {a: b for a, b in kinds.items() if b and a != "blank"}
        if k.get("number (serial/epoch)") and role in cols:
            clog.append(("Dates", f"{role.title()}: Excel serial / Unix numbers converted to dates",
                         k["number (serial/epoch)"], f"column '{cols[role]}'"))
    for role, lbl in (("created", "Created"), ("closed", "Closed"), ("responded", "Responded")):
        if role in cols:
            bad = raw[cols[role]].map(lambda v: not isnull(v)) & df[lbl].isna()
            for i in df.index[bad]:
                v = str(raw.at[i, cols[role]])[:40]
                if role == "created":
                    dq.append((i, "Error", f"Created date unreadable: '{v}'"))
                else:
                    dq.append((i, "Warning", f"{lbl} date unreadable: '{v}' (treated as blank)"))

    # ---- text dimensions
    for role, label in [("status", "Status"), ("category", "Category"), ("location", "Location"), ("assignee", "Assignee")]:
        df[label] = canonicalise(raw[cols[role]], label, clog) if role in cols else None
    df["Priority (source)"] = raw[cols["priority"]].map(lambda v: None if isnull(v) else str(v)) if "priority" in cols else None
    desc = raw[cols["description"]].map(lambda v: None if isnull(v) else str(v)) if "description" in cols else None

    # ---- as-of
    as_of_rule = as_of_cli or rules.get("as_of", {}).get("value", "today")
    latest = max([x for x in (df["Created"].max(), df["Closed"].max()) if not pd.isna(x)] or [pd.Timestamp.now()])
    if str(as_of_rule).lower() == "today":
        as_of = pd.Timestamp(dt.datetime.now().replace(microsecond=0))
    elif str(as_of_rule).lower() == "latest":
        as_of = latest
    else:
        as_of = pd.Timestamp(as_of_rule)
        if len(str(as_of_rule).strip()) <= 10:
            as_of = as_of + pd.Timedelta(hours=23, minutes=59, seconds=59)

    # ---- priority
    pcfg = rules.get("priority_aliases", {})
    aliases = {p: list(BUILTIN_PRIORITY_ALIASES.get(p, [])) for p in PRIOS}
    for p, vals in pcfg.items():
        if not p.startswith("_"):
            aliases.setdefault(p, [])
            aliases[p] = list(vals) + [a for a in aliases[p] if a not in vals]
    # rules-file aliases win over built-ins if the same word appears under two priorities
    seen = {}
    for p, vals in pcfg.items():
        if not p.startswith("_"):
            for v in vals:
                seen[norm(v)] = p
    for p in aliases:
        aliases[p] = [v for v in aliases[p] if seen.get(norm(v), p) == p]
    parse_prio = priority_parser(aliases)
    parse_level = priority_parser(rules.get("impact_urgency_levels", LEVEL_ALIASES))
    matrix = {k: v for k, v in rules.get("priority_matrix", DEFAULT_MATRIX).items() if not k.startswith("_")}
    cp = rules.get("category_priority", {})
    exact = {norm(k): v for k, v in cp.get("exact", {}).items() if not k.startswith("_")}
    kw = [(p, norm(w)) for p, words in cp.get("keywords", {}).items() if not p.startswith("_") for w in words]
    kw_desc = bool(cp.get("search_description", False))
    default_p = rules.get("default_priority", "Medium")
    prio_count = Counter()
    imp = raw[cols["impact"]] if "impact" in cols else None
    urg = raw[cols["urgency"]] if "urgency" in cols else None

    def prio_for(i, src, cat):
        if "priority" in cols:
            p = parse_prio(src)
            if p:
                prio_count["from priority column"] += 1
                return p, "Priority column"
            if not isnull(src):
                dq.append((i, "Warning", f"Priority value '{src}' not recognised; fallback rules used"))
        if imp is not None and urg is not None:
            li, lu = parse_level(imp.at[i]), parse_level(urg.at[i])
            if li and lu and f"{li}|{lu}" in matrix:
                prio_count["impact x urgency matrix"] += 1
                return matrix[f"{li}|{lu}"], f"Matrix {li} impact x {lu} urgency"
        c = norm(cat) if not isnull(cat) else ""
        if c in exact:
            prio_count["category exact rule"] += 1
            return exact[c], "Category rule"
        texts = [c] + ([norm(desc.at[i])] if kw_desc and desc is not None and not isnull(desc.at[i]) else [])
        for t in texts:
            for p, w in kw:
                if w and t and word_in(w, t):
                    prio_count["keyword rule"] += 1
                    return p, f"Keyword '{w}'"
        prio_count["default priority"] += 1
        return default_p, "Default priority"

    pr = [prio_for(i, s, c) for i, s, c in zip(df.index, df["Priority (source)"], df["Category"])]
    df["Priority"] = [p for p, _ in pr]
    df["Priority Rule"] = [r for _, r in pr]

    clock = make_clock(rules)
    per_day = clock["per_day"]
    if "sla_targets_hours" in rules:
        targets_h = {k: float(v) for k, v in rules["sla_targets_hours"].items() if not k.startswith("_")}
    else:
        targets_h = {k: float(v) * per_day for k, v in rules.get("sla_targets_days", {}).items() if not k.startswith("_")}
    resp_t = {k: float(v) for k, v in rules.get("response_targets_hours", {}).items() if not k.startswith("_")}
    response_on = "responded" in cols and bool(resp_t)
    df["SLA Target (hours)"] = df["Priority"].map(targets_h)
    df["SLA Target (days)"] = df["SLA Target (hours)"] / per_day
    unknown_p = df["SLA Target (hours)"].isna()
    if unknown_p.any():
        for i in df.index[unknown_p]:
            dq.append((i, "Error", f"No SLA target defined for priority '{df.at[i, 'Priority']}'"))

    # ---- statuses
    closed_set = [norm(s) for s in rules.get("closed_statuses", [])]
    excl_set = [norm(s) for s in rules.get("excluded_statuses", [])]
    paused_set = [norm(s) for s in rules.get("paused_statuses", DEFAULT_PAUSED)]

    def status_group(v):
        if isnull(v):
            return ""
        k = norm(v)
        for grp, lst in (("Excluded", excl_set), ("Closed", closed_set), ("On Hold", paused_set)):
            if k in lst:
                return grp
        for grp, lst in (("Excluded", excl_set), ("Closed", closed_set), ("On Hold", paused_set)):
            if any(w and word_in(w, k) for w in lst):
                return grp
        return "Open"
    df["Status Group"] = df["Status"].map(status_group)

    paused_h = pd.Series(0.0, index=df.index)
    if "paused" in cols:
        ph = pd.to_numeric(raw[cols["paused"]], errors="coerce")
        unit = str(rules.get("paused_unit", "hours")).lower()
        mult = {"hours": 1, "minutes": 1 / 60, "days": per_day}.get(unit, 1)
        neg = ph < 0
        for i in df.index[neg.fillna(False)]:
            dq.append((i, "Warning", "Negative on-hold time ignored"))
        paused_h = (ph.where(ph >= 0).fillna(0) * mult)

    reopened = pd.Series(False, index=df.index)
    if "reopened" in cols:
        def ro(v):
            if isnull(v):
                return False
            if isinstance(v, (int, float)):
                return v > 0
            k = norm(v)
            return k in ("yes", "y", "true", "reopened") or (k.isdigit() and int(k) > 0)
        reopened = raw[cols["reopened"]].map(ro)

    # ---- duplicates (same ID, different content)
    real_ids = df["Ticket ID"].where(~miss.values) if "id" in cols else pd.Series(None, index=df.index)
    dups = real_ids.notna() & real_ids.duplicated(keep="first")
    for i in df.index[dups]:
        dq.append((i, "Error", "Duplicate ticket ID with different details; later copy excluded"))

    at_risk = float(rules.get("at_risk_threshold", 0.75))
    elapsed, addh = clock["elapsed"], clock["add"]
    sla, tat, age, due, why, resp_h, resp_s = [], [], [], [], [], [], []
    now_cut = as_of
    for i, st_raw, grp, cr, cl, rp, tg, ph, dup in zip(df.index, df["Status"], df["Status Group"], df["Created"],
                                                       df["Closed"], df["Responded"], df["SLA Target (hours)"],
                                                       paused_h, dups):
        due.append(addh(cr, tg + ph) if not pd.isna(cr) and not pd.isna(tg) else pd.NaT)
        # response SLA
        if response_on:
            rt = resp_t.get(df.at[i, "Priority"])
            if pd.isna(cr) or rt is None:
                resp_h.append(np.nan); resp_s.append("")
            elif not pd.isna(rp):
                if rp < cr:
                    dq.append((i, "Warning", "Response date is before created date; response ignored"))
                    resp_h.append(np.nan); resp_s.append("Data issue")
                else:
                    e = elapsed(cr, rp); resp_h.append(e); resp_s.append("Met" if e <= rt else "Breached")
            elif pd.isna(cl) and grp not in ("Closed", "Excluded"):
                e = elapsed(cr, now_cut); resp_h.append(np.nan)
                resp_s.append("Awaiting - Overdue" if e > rt else "Awaiting")
            else:
                resp_h.append(np.nan); resp_s.append("Not recorded")
        if dup:
            sla.append("Excluded"); tat.append(np.nan); age.append(np.nan); why.append("Duplicate ID"); continue
        if grp == "Excluded":
            sla.append("Excluded"); tat.append(np.nan); age.append(np.nan); why.append(f"Status '{st_raw}' is excluded"); continue
        if pd.isna(cr):
            if not any(x[0] == i and x[2].startswith("Created date unreadable") for x in dq[-3:]):
                dq.append((i, "Error", "Created date missing"))
            sla.append("Data issue"); tat.append(np.nan); age.append(np.nan); why.append("No usable created date"); continue
        if pd.isna(tg):
            sla.append("Data issue"); tat.append(np.nan); age.append(np.nan); why.append("No SLA target"); continue
        if cr > as_of:
            dq.append((i, "Warning", "Created date is after the as-of date (future date?)"))
        if not pd.isna(cl):
            if cl < cr:
                dq.append((i, "Error", "Closed date is before created date"))
                sla.append("Data issue"); tat.append(np.nan); age.append(np.nan); why.append("Closed before created"); continue
            if cl > as_of + pd.Timedelta(days=1):
                dq.append((i, "Warning", "Closed date is after the as-of date (future date?)"))
            if st_raw is not None and grp != "Closed":
                dq.append((i, "Warning", f"Has a closed date but status is '{st_raw}'; treated as closed"))
            e = max(0.0, elapsed(cr, cl) - ph)
            if e / per_day > 365:
                dq.append((i, "Warning", "Resolution took over a year; check the dates"))
            tat.append(e); age.append(np.nan)
            sla.append("Met" if e <= tg else "Breached")
            why.append(f"Closed in {e / per_day:.2f} d vs target {tg / per_day:g} d" + (f" (less {ph:g} h on hold)" if ph else ""))
        else:
            if grp == "Closed":
                dq.append((i, "Error", "Status says closed but closed date is missing"))
                sla.append("Data issue"); tat.append(np.nan); age.append(np.nan); why.append("Closed status without date"); continue
            e = max(0.0, elapsed(cr, as_of) - ph)
            tat.append(np.nan); age.append(e)
            if grp == "On Hold":
                sla.append("Open - On Hold")
                why.append(f"On hold ('{st_raw}'), clock paused; {e / per_day:.1f} d used of {tg / per_day:g} d")
                continue
            sla.append("Open - Overdue" if e > tg else ("Open - At Risk" if e >= at_risk * tg else "Open - On Track"))
            why.append(f"Open {e / per_day:.2f} d vs target {tg / per_day:g} d")
    df["Due Date"] = due
    df["TAT (days)"] = np.array(tat, dtype=float) / per_day
    df["Days Open"] = np.array(age, dtype=float) / per_day
    df["SLA Status"] = sla
    df["Reason"] = why
    df["Response (hours)"] = resp_h if response_on else np.nan
    df["Response SLA"] = resp_s if response_on else ""
    df["On Hold (hours)"] = paused_h
    df["Reopened"] = reopened
    df["Overrun (days)"] = np.where(df["SLA Status"] == "Breached", df["TAT (days)"] - df["SLA Target (days)"],
                                   np.where(df["SLA Status"] == "Open - Overdue", df["Days Open"] - df["SLA Target (days)"], np.nan))
    bins = [-0.001, 2, 7, 14, 30, 60, np.inf]
    blabels = ["0-2 d", "3-7 d", "8-14 d", "15-30 d", "31-60 d", "60+ d"]
    is_open = df["SLA Status"].astype(str).str.startswith("Open")
    df["Aging Bucket"] = pd.cut(df["Days Open"], bins=bins, labels=blabels).astype(object).where(is_open, None)
    df["Month"] = df["Created"].dt.to_period("M").dt.to_timestamp()
    df["Created Weekday"] = df["Created"].dt.dayofweek.map(lambda x: WEEKDAYS[int(x)] if not pd.isna(x) else None)
    has_times = (df["Created"].dropna() != df["Created"].dropna().dt.normalize()).mean() > 0.5 if df["Created"].notna().any() else False
    if has_times:
        hr = df["Created"].dt.hour
        df["Created Shift"] = np.where(df["Created"].isna(), None,
                                       np.where((hr >= 9) & (hr < 18) & (df["Created"].dt.dayofweek < 5), "Office hours",
                                                "Out of hours / weekend"))
    else:
        df["Created Shift"] = None
    for c in ("Category", "Location", "Assignee"):
        if df[c].isna().all():
            continue
        if c == "Category":
            blank = df[c].isna() & ~df["SLA Status"].isin(["Excluded"])
            for i in df.index[blank]:
                dq.append((i, "Warning", "Category blank"))

    # ---- metrics
    overall = overall_row(df, response_on)
    target = float(rules.get("compliance_target", 0.9))
    margin = float(rules.get("rag_amber_margin", 0.1))
    comp = overall["Compliance %"]
    rag = "No data" if pd.isna(comp) else ("GREEN" if comp >= target else ("AMBER" if comp >= target - margin else "RED"))

    breakdowns = {}
    top_n = int(rules.get("top_n", 15))
    for b in rules.get("breakdowns", ["priority", "category", "location", "assignee"]):
        col = {"priority": "Priority", "category": "Category", "location": "Location", "assignee": "Assignee"}.get(b)
        if not col or (b != "priority" and b not in cols):
            continue
        key = df[col].fillna("(blank)").astype(str)
        tab = summarize(df, key, response_on)
        if b == "priority":
            tab = tab.reindex([p for p in PRIOS if p in tab.index] + [p for p in tab.index if p not in PRIOS])
        else:
            tab = tab.sort_values("Tickets", ascending=False)
            if len(tab) > top_n:
                keep = set(tab.index[:top_n])
                other = f"Other ({len(tab) - top_n} more)"
                k2 = key.where(key.isin(keep), other)
                t2 = summarize(df, k2, response_on)
                tab = t2.reindex(list(tab.index[:top_n]) + [other])
        breakdowns[col] = tab

    monthly = None
    if df["Month"].notna().any():
        mk = df["Month"].dt.strftime("%Y-%m")
        m = summarize(df.assign(_m=mk), mk, response_on).sort_index()
        closed_in = df[df["Closed"].notna() & (df["SLA Status"] != "Excluded")].groupby(df["Closed"].dt.strftime("%Y-%m")).size()
        m["Closed in Month"] = closed_in.reindex(m.index).fillna(0).astype(int)
        monthly = m

    min_n = max(10, int(0.01 * overall["Closed"])) if overall["Closed"] >= 50 else max(3, int(overall["Closed"] * 0.1))
    dims = ["Priority", "Category", "Location", "Assignee", "Created Weekday", "Created Shift"]
    drivers = drivers_table(df, dims, min_n)
    latest_ts = latest
    findings = make_findings(df, overall, rag, target, at_risk, breakdowns, monthly, drivers, dq, targets_h, per_day,
                             response_on, as_of, as_of_rule, latest_ts, min_n)

    meta = dict(input=os.path.abspath(input_path), sheet=sheet_used, rows_loaded=n_loaded, rows=len(df), cols=cols,
                col_log=col_log, day_first_how=df_how, date_kinds=date_kinds, as_of=as_of, as_of_rule=as_of_rule,
                clock=clock, targets_h=targets_h, per_day=per_day, resp_t=resp_t, response_on=response_on,
                target=target, margin=margin, rag=rag, at_risk=at_risk, prio_count=prio_count,
                closed_statuses=rules.get("closed_statuses", []), excluded_statuses=rules.get("excluded_statuses", []),
                paused_statuses=rules.get("paused_statuses", DEFAULT_PAUSED), default_p=default_p, generated=t0,
                title=rules.get("report_title", "SLA Performance Report"), org=rules.get("organisation", ""),
                excluded=int((df["SLA Status"] == "Excluded").sum()), matrix=matrix, has_matrix=imp is not None and urg is not None,
                kw_desc=kw_desc, min_n=min_n, reopen_on="reopened" in cols, removed=len(removed))
    out_path = out_path or os.path.join(os.path.dirname(os.path.abspath(input_path)),
                                        f"SLA_Report_{os.path.splitext(os.path.basename(input_path))[0]}_{t0:%Y%m%d_%H%M}.xlsx")
    write_report(out_path, df, overall, breakdowns, monthly, findings, drivers, dq, clog, removed, meta)
    pbi_dir = write_powerbi_kit(out_path, df, overall, findings, drivers, dq, meta) if powerbi else None
    return dict(out=out_path, powerbi=pbi_dir, df=df, overall=overall, rag=rag, findings=findings, drivers=drivers,
                dq=dq, clog=clog, removed=removed, meta=meta, breakdowns=breakdowns, monthly=monthly)


# ============================================================================ findings
def make_findings(df, ov, rag, target, at_risk, bd, monthly, drivers, dq, targets_h, per_day, response_on, as_of,
                  as_of_rule, latest, min_n):
    F_ = []

    def add(kind, text, action=""):
        F_.append({"Type": kind, "Finding": text, "Suggested action": action})

    comp = ov["Compliance %"]
    if pd.notna(comp):
        gap = int(math.ceil(max(0.0, target * ov["Closed"] - ov["Met"]) / max(1e-9, 1))) if comp < target else 0
        add("What happened", f"Overall SLA compliance is {comp:.1%} against a {target:.0%} target ({rag}). "
            f"{int(ov['Met']):,} closed tickets met the SLA and {int(ov['Breached']):,} breached it.",
            f"About {gap:,} more tickets would have needed to close on time to reach {target:.0%}." if gap else
            "Target met; keep monitoring the at-risk list.")
    else:
        add("What happened", "No closed tickets could be scored yet, so compliance cannot be calculated.")
    if ov["Open"]:
        oldest = df.loc[df["SLA Status"].astype(str).str.startswith("Open"), "Days Open"].max()
        add("What happened", f"{int(ov['Open']):,} tickets are still open: {int(ov['Open Overdue']):,} overdue, "
            f"{int(ov['Open At Risk']):,} at risk (≥{at_risk:.0%} of target used)"
            + (f", {int(ov['On Hold']):,} on hold" if ov["On Hold"] else "") + f". Oldest open ticket: {oldest:.0f} days.",
            "Work the 'Open Overdue' sheet from the top; it is sorted by days overdue.")
    if response_on and pd.notna(ov.get("Response Compliance %", np.nan)):
        add("What happened", f"First-response compliance is {ov['Response Compliance %']:.1%}.",
            "Slow first response usually means tickets wait in a queue before anyone owns them.")
    pt = bd.get("Priority")
    if pt is not None and pt["Compliance %"].notna().sum() >= 2:
        w = pt["Compliance %"].idxmin()
        add("Why", f"Weakest priority: {w}, at {pt.loc[w, 'Compliance %']:.1%} compliance "
            f"(target {targets_h.get(w, np.nan) / per_day:g} days, median TAT {pt.loc[w, 'Median TAT (days)']:.1f} days).",
            f"Check whether {w} tickets are being picked up and escalated fast enough, or whether the target is realistic.")
    if drivers is not None and len(drivers):
        tot_b = int(ov["Breached"])
        top = drivers[(drivers["Lift"] >= 1.15) & (drivers["Excess breaches"] >= max(2, 0.02 * tot_b))
                      & (drivers["Z-score"] >= 1.96) & (drivers["Dimension"] != "Priority")].head(4)
        for _, r in top.iterrows():
            add("Why", f"{r['Dimension']} '{r['Value']}' drives breaches: {r['Share of breaches']:.0%} of all breaches from "
                f"{r['Share of closed']:.0%} of closed tickets (breach rate {r['Breach rate']:.0%} vs {r['Overall breach rate']:.0%} "
                f"overall), about {r['Excess breaches']:.0f} more breaches than expected.",
                f"Review process, staffing and parts for {r['Dimension'].lower()} '{r['Value']}' first; it is the largest "
                f"source of avoidable breaches.")
        good = drivers[(drivers["Lift"] <= 0.7) & (drivers["Z-score"] <= -1.96) & drivers["Dimension"].isin(["Assignee", "Location"])
                       & (drivers["Closed"] >= max(min_n, 10))].sort_values("Excess breaches").head(1)
        for _, r in good.iterrows():
            add("Why", f"Best performer: {r['Dimension'].lower()} '{r['Value']}' breaches only {r['Breach rate']:.0%} of tickets "
                f"vs {r['Overall breach rate']:.0%} overall.", "Use its way of working as the benchmark for weaker teams.")
    cat = bd.get("Category")
    if cat is not None and cat["Breached"].sum() > 0:
        c = cat[~cat.index.astype(str).str.startswith("Other (")].sort_values("Breached", ascending=False)
        cum = c["Breached"].cumsum() / cat["Breached"].sum()
        k = int((cum < 0.8).sum()) + 1
        if 0 < k < len(cat) and len(cat) >= 4:
            add("Why", f"Pareto: {k} of {len(cat)} categories ({', '.join(map(str, c.index[:min(k, 4)]))}"
                f"{'…' if k > 4 else ''}) cause 80% of all breaches.", "Focus improvement on these few categories.")
    for dim in ("Created Weekday", "Created Shift"):
        if dim in df.columns and df[dim].notna().any():
            d = df[df["SLA Status"].isin(["Met", "Breached"]) & df[dim].notna()]
            if len(d) >= 30:
                rate = (d["SLA Status"] == "Breached").groupby(d[dim]).agg(["mean", "size"])
                rate = rate[rate["size"] >= max(10, min_n)]
                if len(rate) >= 2 and rate["mean"].max() - rate["mean"].min() >= 0.10:
                    hi, lo = rate["mean"].idxmax(), rate["mean"].idxmin()
                    p1, n1, p2, n2 = rate.loc[hi, "mean"], rate.loc[hi, "size"], rate.loc[lo, "mean"], rate.loc[lo, "size"]
                    pp = (p1 * n1 + p2 * n2) / (n1 + n2)
                    se = math.sqrt(pp * (1 - pp) * (1 / n1 + 1 / n2)) if 0 < pp < 1 else 0
                    if not se or (p1 - p2) / se < 1.96:
                        continue
                    label = "raised on" if dim == "Created Weekday" else "raised"
                    add("Why", f"Tickets {label} {hi} breach {rate.loc[hi, 'mean']:.0%} of the time vs {rate.loc[lo, 'mean']:.0%} "
                        f"for {lo}.", f"Check cover and hand-over for tickets raised {hi}.")
    if monthly is not None and len(monthly) >= 2:
        mm = monthly[monthly["Closed"] >= max(5, min_n // 2)]
        if len(mm) >= 2:
            last, prev = mm.index[-1], mm.index[-2]
            d_ = mm.loc[last, "Compliance %"] - mm.loc[prev, "Compliance %"]
            add("Trend", f"Compliance moved from {mm.loc[prev, 'Compliance %']:.1%} ({_mname(prev)}) to "
                f"{mm.loc[last, 'Compliance %']:.1%} ({_mname(last)}), {'up' if d_ >= 0 else 'down'} {abs(d_) * 100:.1f} points. "
                f"Best month: {_mname(mm['Compliance %'].idxmax())} ({mm['Compliance %'].max():.1%}); worst: "
                f"{_mname(mm['Compliance %'].idxmin())} ({mm['Compliance %'].min():.1%}).",
                "Note: the latest month may still have open tickets, which can move its figure.")
        recent = monthly.tail(3)
        raised, closed = int(recent["Tickets"].sum()), int(recent["Closed in Month"].sum())
        if raised:
            add("Trend", f"Last {len(recent)} months: {raised:,} tickets raised vs {closed:,} closed — the backlog is "
                f"{'growing' if raised > closed * 1.05 else ('shrinking' if closed > raised * 1.05 else 'stable')}.",
                "If raised keeps exceeding closed, add capacity before compliance drops." if raised > closed * 1.05 else "")
    br = df[df["SLA Status"] == "Breached"]
    if len(br) >= 5:
        near = (br["Overrun (days)"] <= np.maximum(1.0, 0.1 * br["SLA Target (days)"])).mean()
        add("Why", f"{near:.0%} of breaches missed the target by a small margin (≤1 day or ≤10% of target); median "
            f"overrun is {br['Overrun (days)'].median():.1f} days.",
            "Near misses are the cheapest wins: an at-risk alert at 75% of target can turn many into 'Met'."
            if near >= 0.25 else "Breaches are mostly large overruns: look for stuck tickets (parts, approvals, vendor).")
    op = df[df["SLA Status"].astype(str).str.startswith("Open")]
    if len(op) >= 5:
        old = (op["Days Open"] > 30).mean()
        if old > 0:
            add("Backlog", f"{old:.0%} of the open backlog is older than 30 days.", "Review old tickets: close, escalate or cancel them.")
    loc = bd.get("Location")
    if loc is not None and len(loc):
        top = loc[~loc.index.astype(str).str.startswith("Other (")]
        if len(top) and ov["Tickets"]:
            add("What happened", f"Busiest location: {top.index[0]} with {int(top.iloc[0]['Tickets']):,} tickets "
                f"({top.iloc[0]['Tickets'] / ov['Tickets']:.1%} of all).")
    if str(as_of_rule).lower() == "today" and (as_of - latest).days > 60:
        add("Data quality", f"The data ends on {latest:%d-%b-%Y}, {(as_of - latest).days} days before the as-of date, so open "
            "tickets look older than they really are.", "If this is an old extract, run with --as-of latest.")
    n_err = sum(1 for x in dq if x[1] == "Error")
    n_warn = sum(1 for x in dq if x[1] == "Warning")
    add("Data quality", f"{n_err:,} errors and {n_warn:,} warnings found; {int(ov['Data Issues']):,} tickets could not be "
        "scored and are listed on the Data Quality sheet.", "Fix these at source so next month's report is complete." if n_err else "")
    return F_


def _mname(ym):
    try:
        return pd.Timestamp(str(ym) + "-01").strftime("%b %Y")
    except ValueError:
        return str(ym)


# ============================================================================ excel writer
NAVY, TEAL, LIGHT, GREY = "1F3864", "2E75B6", "DDEBF7", "F2F2F2"
GREEN_, AMBER_, RED_ = "C6EFCE", "FFEB9C", "F8CBAD"
FONT = "Arial"
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
RAG_FILL = {"GREEN": GREEN_, "AMBER": AMBER_, "RED": RED_, "No data": "EDEDED"}
RAG_FONT = {"GREEN": "006100", "AMBER": "7F6000", "RED": "9C0006", "No data": "595959"}
STATUS_COLORS = {"Met": "70AD47", "Breached": "C00000", "Open - On Track": "5B9BD5", "Open - At Risk": "FFC000",
                 "Open - Overdue": "ED7D31", "Open - On Hold": "A5A5A5", "Data issue": "7F7F7F"}


def F(bold=False, size=10, color="000000", italic=False):
    return Font(name=FONT, bold=bold, size=size, color=color, italic=italic)


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


def header(ws, row, names, col=1, color=NAVY):
    for j, n in enumerate(names):
        c = ws.cell(row=row, column=col + j, value=n)
        c.font = F(True, 10, "FFFFFF"); c.fill = fill(color); c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def title(ws, text, sub=None):
    ws.sheet_view.showGridLines = False
    ws["A1"] = text; ws["A1"].font = F(True, 16, NAVY)
    if sub:
        ws["A2"] = sub; ws["A2"].font = F(False, 9, "595959", True)


def clean(v):
    if v is None:
        return None
    if isinstance(v, (pd.Timestamp, dt.datetime)):
        return None if pd.isna(v) else pd.Timestamp(v).to_pydatetime()
    if isinstance(v, (bool, np.bool_)):
        return bool(v)
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, (float, np.floating)):
        return None if np.isnan(v) else float(v)
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    return v


def write_table(ws, r0, df_, fmts=None, index_name=None, col0=1, styled=None):
    names = ([index_name] if index_name else []) + list(df_.columns)
    header(ws, r0, names, col0)
    styled = (len(df_) * len(names) <= 250000) if styled is None else styled
    fm = [(fmts or {}).get(n) for n in names]
    for i, (idx, row) in enumerate(df_.iterrows()):
        vals = ([idx] if index_name else []) + list(row.values)
        for j, v in enumerate(vals):
            c = ws.cell(row=r0 + 1 + i, column=col0 + j, value=clean(v))
            if styled:
                c.font = F(); c.border = BORDER
            if fm[j]:
                c.number_format = fm[j]
    return r0 + len(df_)


BFMT = {"Compliance %": "0.0%", "Response Compliance %": "0.0%", "Avg TAT (days)": "0.0", "Median TAT (days)": "0.0",
        "P90 TAT (days)": "0.0", "Tickets": "#,##0", "Closed": "#,##0", "Open": "#,##0", "Met": "#,##0",
        "Breached": "#,##0", "Open Overdue": "#,##0", "Open At Risk": "#,##0", "On Hold": "#,##0", "Data Issues": "#,##0",
        "Closed in Month": "#,##0", "SLA Target (days)": "0.##"}


def add_compliance_format(ws, rng, target, margin):
    first = rng.split(":")[0]
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(ISNUMBER({first}),{first}>={target})'], fill=fill(GREEN_)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(ISNUMBER({first}),{first}<{target},{first}>={target - margin})'], fill=fill(AMBER_)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(ISNUMBER({first}),{first}<{target - margin})'], fill=fill(RED_)))


def _chart_common(ch, title_):
    ch.title = title_; ch.roundedCorners = False
    try:
        ch.title.overlay = False
    except AttributeError:
        pass
    if ch.legend is not None:
        ch.legend.overlay = False
    return ch


def _labels(val=False, pct=False):
    d = DataLabelList()
    d.showVal, d.showPercent = val, pct
    d.showSerName = d.showCatName = d.showLegendKey = d.showLeaderLines = False
    return d


def write_report(path, df, overall, breakdowns, monthly, findings, drivers, dq, clog, removed, m):
    wb = Workbook()
    ws = wb.active; ws.title = "Dashboard"
    cd = wb.create_sheet("Chart Data")
    # ---------------- Ticket Detail first (dashboard formulas point at it)
    det_cols = ["Source Row", "Ticket ID", "Created", "Closed", "Status", "Status Group", "Category", "Location",
                "Assignee", "Priority (source)", "Priority", "Priority Rule", "SLA Target (days)", "Due Date",
                "TAT (days)", "Days Open", "Overrun (days)", "SLA Status", "Aging Bucket", "Reason"]
    if m["response_on"]:
        det_cols += ["Responded", "Response (hours)", "Response SLA"]
    if m["cols"].get("paused"):
        det_cols += ["On Hold (hours)"]
    if m["reopen_on"]:
        det_cols += ["Reopened"]
    dfmt = {"Created": "dd-mmm-yyyy hh:mm", "Closed": "dd-mmm-yyyy hh:mm", "Responded": "dd-mmm-yyyy hh:mm",
            "Due Date": "dd-mmm-yyyy hh:mm", "TAT (days)": "0.00", "Days Open": "0.00", "Overrun (days)": "0.00",
            "SLA Target (days)": "0.##", "Response (hours)": "0.0", "On Hold (hours)": "0.0"}
    sd = wb.create_sheet("Ticket Detail")
    title(sd, "Every ticket with the rule result",
          "One row per cleaned input row. 'Reason' explains each decision; 'Source Row' is the row number in your file.")
    write_table(sd, 4, df[det_cols].reset_index(drop=True), dfmt)
    _widths(sd, det_cols)
    last = 4 + len(df)
    L = {c: get_column_letter(det_cols.index(c) + 1) for c in det_cols}
    sc = L["SLA Status"]
    rng = f"{sc}5:{sc}{max(last, 5)}"
    for val, colr in [("Met", GREEN_), ("Breached", RED_), ("Open - Overdue", RED_), ("Open - At Risk", AMBER_),
                      ("Open - On Hold", "E7E6E6"), ("Data issue", "D9D9D9")]:
        sd.conditional_formatting.add(rng, FormulaRule(formula=[f'${sc}5="{val}"'], fill=fill(colr)))
    sd.freeze_panes = "C5"; sd.auto_filter.ref = f"A4:{get_column_letter(len(det_cols))}{max(last, 5)}"

    # ---------------- Dashboard (live formulas on Ticket Detail)
    title(ws, m["title"] + (f" — {m['org']}" if m["org"] else ""),
          f"Source: {os.path.basename(m['input'])}" + (f" (sheet '{m['sheet']}')" if m["sheet"] else "") +
          f"  |  As of {m['as_of']:%d-%b-%Y %H:%M}  |  Generated {m['generated']:%d-%b-%Y %H:%M} by SLA Report Bot v{VERSION}")
    ws.column_dimensions["A"].width = 2
    for j in range(2, 15):
        ws.column_dimensions[get_column_letter(j)].width = 12.5
    SS = f"'Ticket Detail'!${sc}$5:${sc}${max(last, 5)}"
    TT = f"'Ticket Detail'!${L['TAT (days)']}$5:${L['TAT (days)']}${max(last, 5)}"
    ws["N3"] = m["target"]; ws["N3"].number_format = "0%"; ws["N3"].font = F(True, 9, "595959")
    ws["M3"] = "Target:"; ws["M3"].font = F(False, 9, "595959"); ws["M3"].alignment = Alignment(horizontal="right")
    met_f, br_f = f'COUNTIF({SS},"Met")', f'COUNTIF({SS},"Breached")'
    tiles = [
        ("SLA compliance", f'=IF(({met_f}+{br_f})=0,"-",{met_f}/({met_f}+{br_f}))', "0.0%", "Met ÷ (Met + Breached)"),
        ("RAG status", f'=IF(ISNUMBER(B5),IF(B5>=$N$3,"GREEN",IF(B5>=$N$3-{m["margin"]},"AMBER","RED")),"No data")', "@",
         f"Amber within {m['margin']:.0%} of target"),
        ("Tickets in scope", f'=COUNTA({SS})-COUNTIF({SS},"Excluded")', "#,##0", f"{m['excluded']:,} excluded by rules"),
        ("Met SLA", f"={met_f}", "#,##0", "closed on time"),
        ("Breached SLA", f"={br_f}", "#,##0", "closed late"),
        ("Median TAT (days)", f'=IFERROR(MEDIAN({TT}),"-")', "0.0", "closed tickets"),
        ("Open backlog", f'=COUNTIF({SS},"Open*")', "#,##0", "not yet closed"),
        ("Open – overdue", f'=COUNTIF({SS},"Open - Overdue")', "#,##0", "past target now"),
        ("Open – at risk", f'=COUNTIF({SS},"Open - At Risk")', "#,##0", f"≥{m['at_risk']:.0%} of target used"),
        ("Open – on hold", f'=COUNTIF({SS},"Open - On Hold")', "#,##0", "clock paused"),
        ("Avg TAT (days)", f'=IFERROR(AVERAGE({TT}),"-")', "0.0", "closed tickets"),
        ("Data issues", f'=COUNTIF({SS},"Data issue")', "#,##0", "not scored – fix at source"),
    ]
    if m["response_on"]:
        RS = f"'Ticket Detail'!${L['Response SLA']}$5:${L['Response SLA']}${max(last, 5)}"
        tiles[9] = ("Response compliance", f'=IFERROR(COUNTIF({RS},"Met")/(COUNTIF({RS},"Met")+COUNTIF({RS},"Breached")),"-")',
                    "0.0%", "first response in time")
    for t_i, (lab, fml, fmt, sub) in enumerate(tiles):
        r = 4 if t_i < 6 else 9
        c = 2 + (t_i % 6) * 2
        ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + 1)
        ws.merge_cells(start_row=r + 1, start_column=c, end_row=r + 2, end_column=c + 1)
        ws.merge_cells(start_row=r + 3, start_column=c, end_row=r + 3, end_column=c + 1)
        a = ws.cell(r, c, lab); a.font = F(True, 9, "FFFFFF"); a.fill = fill(NAVY)
        a.alignment = Alignment(horizontal="center", vertical="center")
        v = ws.cell(r + 1, c, fml); v.font = F(True, 20, NAVY); v.number_format = fmt; v.fill = fill(LIGHT)
        v.alignment = Alignment(horizontal="center", vertical="center")
        s = ws.cell(r + 3, c, sub); s.font = F(False, 8, "595959", True); s.fill = fill(LIGHT)
        s.alignment = Alignment(horizontal="center", vertical="center")
        for rr in range(r, r + 4):
            for cc in (c, c + 1):
                ws.cell(rr, cc).border = BORDER
                if rr > r:
                    ws.cell(rr, cc).fill = fill(LIGHT)
    for rr in (5, 6, 10, 11):
        ws.row_dimensions[rr].height = 18
    for cell, val in (("B5", None), ("D5", None)):
        pass
    for addr in ("B5", "D5"):
        ws.conditional_formatting.add(f"{addr}:{chr(ord(addr[0]) + 1)}6", FormulaRule(formula=['$D$5="GREEN"'], fill=fill(GREEN_)))
        ws.conditional_formatting.add(f"{addr}:{chr(ord(addr[0]) + 1)}6", FormulaRule(formula=['$D$5="AMBER"'], fill=fill(AMBER_)))
        ws.conditional_formatting.add(f"{addr}:{chr(ord(addr[0]) + 1)}6", FormulaRule(formula=['$D$5="RED"'], fill=fill(RED_)))
    r = 14
    ws.cell(r, 2, "What happened and why").font = F(True, 12, NAVY)
    shown = [f_ for f_ in findings if f_["Type"] in ("What happened", "Why", "Trend")][:7]
    for i, f_ in enumerate(shown):
        rr = r + 1 + i
        ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=13)
        c = ws.cell(rr, 2, f"{f_['Type']}: {f_['Finding']}")
        c.font = F(size=9); c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[rr].height = 26
    ws.cell(r + 1 + len(shown), 2, "Full list with suggested actions: see the 'Insights' sheet.").font = F(False, 8, "595959", True)

    # ---------------- chart data + charts
    cd.sheet_view.showGridLines = False
    cd["A1"] = "Chart data (values behind the dashboard charts)"; cd["A1"].font = F(True, 12, NAVY)
    crow = 3
    chart_top = r + len(shown) + 3

    def block(title_, frame):
        nonlocal crow
        cd.cell(crow, 1, title_).font = F(True, 10, NAVY)
        end = write_table(cd, crow + 1, frame, {c: ("0.0%" if "%" in c else "#,##0") for c in frame.columns}, frame.index.name or "Item")
        start = crow + 1
        crow = end + 3
        return start, end

    anchors = [f"B{chart_top}", f"H{chart_top}", f"B{chart_top + 17}", f"H{chart_top + 17}", f"B{chart_top + 34}", f"H{chart_top + 34}"]
    ai = 0
    pt = breakdowns.get("Priority")
    if pt is not None and len(pt):
        fr = pt[["Compliance %"]].copy(); fr.index.name = "Priority"
        s0, e0 = block("Compliance by priority", fr)
        ch = _chart_common(BarChart(), "SLA compliance by priority"); ch.type = "bar"
        ch.add_data(Reference(cd, min_col=2, min_row=s0, max_row=e0), titles_from_data=True)
        ch.set_categories(Reference(cd, min_col=1, min_row=s0 + 1, max_row=e0))
        ch.x_axis.scaling.orientation = "maxMin"; ch.y_axis.scaling.min = 0; ch.y_axis.scaling.max = 1
        ch.y_axis.number_format = "0%"; ch.legend = None; ch.x_axis.delete = False; ch.y_axis.delete = False
        ch.series[0].graphicalProperties.solidFill = TEAL
        ch.dataLabels = _labels(val=True)
        ch.height, ch.width = 7.5, 14.5
        ws.add_chart(ch, anchors[ai]); ai += 1
    st = df["SLA Status"].value_counts()
    order = [s for s in STATUS_COLORS if s in st.index and st[s] > 0]
    if order:
        fr = pd.DataFrame({"Tickets": [int(st[s]) for s in order]}, index=pd.Index(order, name="SLA status"))
        s0, e0 = block("Tickets by SLA status", fr)
        ch = _chart_common(PieChart(), "Where every ticket stands")
        ch.add_data(Reference(cd, min_col=2, min_row=s0, max_row=e0), titles_from_data=True)
        ch.set_categories(Reference(cd, min_col=1, min_row=s0 + 1, max_row=e0))
        for k, s in enumerate(order):
            p = DataPoint(idx=k); p.graphicalProperties.solidFill = STATUS_COLORS[s]; ch.series[0].dPt.append(p)
        ch.dataLabels = _labels(pct=True)
        ch.legend.position = "r"; ch.height, ch.width = 7.5, 14.5
        ws.add_chart(ch, anchors[ai]); ai += 1
    if monthly is not None and len(monthly):
        mt = monthly.tail(18)
        fr = pd.DataFrame({"Raised": mt["Tickets"].astype(int).values, "Closed": mt["Closed in Month"].astype(int).values,
                           "Compliance %": mt["Compliance %"].values}, index=pd.Index([_mname(x) for x in mt.index], name="Month"))
        s0, e0 = block("Monthly trend", fr)
        bar = _chart_common(BarChart(), "Monthly volume (bars) and compliance (line)"); bar.type = "col"
        bar.add_data(Reference(cd, min_col=2, max_col=3, min_row=s0, max_row=e0), titles_from_data=True)
        bar.set_categories(Reference(cd, min_col=1, min_row=s0 + 1, max_row=e0))
        bar.series[0].graphicalProperties.solidFill = "9DC3E6"; bar.series[1].graphicalProperties.solidFill = NAVY
        bar.x_axis.delete = False; bar.y_axis.delete = False; bar.y_axis.title = "Tickets"
        ln = LineChart()
        ln.add_data(Reference(cd, min_col=4, min_row=s0, max_row=e0), titles_from_data=True)
        ln.y_axis.axId = 200; ln.y_axis.number_format = "0%"; ln.y_axis.scaling.min = 0; ln.y_axis.scaling.max = 1
        ln.y_axis.crosses = "max"; ln.y_axis.delete = False; ln.y_axis.title = "Compliance"
        ln.series[0].graphicalProperties.line.solidFill = "C00000"; ln.series[0].graphicalProperties.line.width = 28000
        ln.series[0].smooth = False
        bar += ln
        bar.legend.position = "b"; bar.height, bar.width = 7.5, 14.5
        ws.add_chart(bar, anchors[ai]); ai += 1
    for name in ("Category", "Assignee", "Location"):
        t = breakdowns.get(name)
        if t is None or not len(t) or ai >= 5:
            continue
        t2 = t[~t.index.astype(str).str.startswith("Other (")].sort_values("Breached", ascending=False).head(10)
        if t2["Breached"].sum() == 0 and t2["Met"].sum() == 0:
            continue
        fr = t2[["Met", "Breached", "Open"]].astype(int); fr.index.name = name
        s0, e0 = block(f"Top {name.lower()} by breaches", fr)
        plural = {"Category": "categories", "Assignee": "assignees", "Location": "locations"}[name]
        ch = _chart_common(BarChart(), f"Top {len(fr)} {plural} by breaches"); ch.type = "bar"
        ch.grouping = "stacked"; ch.overlap = 100
        ch.add_data(Reference(cd, min_col=2, max_col=4, min_row=s0, max_row=e0), titles_from_data=True)
        ch.set_categories(Reference(cd, min_col=1, min_row=s0 + 1, max_row=e0))
        for sr, colr in zip(ch.series, ("70AD47", "C00000", "5B9BD5")):
            sr.graphicalProperties.solidFill = colr
        ch.x_axis.scaling.orientation = "maxMin"; ch.x_axis.delete = False; ch.y_axis.delete = False
        ch.legend.position = "b"; ch.height, ch.width = 7.5, 14.5
        ws.add_chart(ch, anchors[ai]); ai += 1
    op = df[df["SLA Status"].astype(str).str.startswith("Open")]
    if len(op):
        labs = ["0-2 d", "3-7 d", "8-14 d", "15-30 d", "31-60 d", "60+ d"]
        a = op.groupby(["Aging Bucket", "SLA Status"]).size().unstack(fill_value=0).reindex(labs, fill_value=0)
        cols_ = [c for c in ("Open - On Track", "Open - At Risk", "Open - Overdue", "Open - On Hold") if c in a.columns]
        fr = a[cols_].astype(int); fr.index.name = "Age"
        s0, e0 = block("Open backlog by age", fr)
        ch = _chart_common(BarChart(), "Open backlog by age"); ch.type = "col"; ch.grouping = "stacked"; ch.overlap = 100
        ch.add_data(Reference(cd, min_col=2, max_col=1 + len(cols_), min_row=s0, max_row=e0), titles_from_data=True)
        ch.set_categories(Reference(cd, min_col=1, min_row=s0 + 1, max_row=e0))
        for sr, c in zip(ch.series, cols_):
            sr.graphicalProperties.solidFill = STATUS_COLORS[c]
        ch.x_axis.delete = False; ch.y_axis.delete = False; ch.legend.position = "b"; ch.height, ch.width = 7.5, 14.5
        ws.add_chart(ch, anchors[min(ai, 5)]); ai += 1
    cd.column_dimensions["A"].width = 30
    for j in range(2, 8):
        cd.column_dimensions[get_column_letter(j)].width = 14

    # ---------------- Insights
    si = wb.create_sheet("Insights", 1)
    title(si, "What happened, why, and what to do", "Every finding is calculated from the data; nothing is typed by hand.")
    fdf = pd.DataFrame(findings)
    end = write_table(si, 4, fdf.reset_index(drop=True))
    for rr in range(5, end + 1):
        for cc in (2, 3):
            si.cell(rr, cc).alignment = Alignment(wrap_text=True, vertical="top")
        si.row_dimensions[rr].height = 45
    si.column_dimensions["A"].width = 16; si.column_dimensions["B"].width = 90; si.column_dimensions["C"].width = 60
    r0 = end + 3
    si.cell(r0 - 1, 1, f"Breach drivers — groups with at least {m['min_n']} closed tickets, ranked by excess breaches").font = F(True, 11, NAVY)
    si.cell(r0 - 1, 1).alignment = Alignment(wrap_text=False)
    if drivers is not None and len(drivers):
        dv = drivers.head(40)
        end2 = write_table(si, r0, dv, {"Breach rate": "0.0%", "Overall breach rate": "0.0%", "Lift": "0.00x",
                                        "Share of closed": "0.0%", "Share of breaches": "0.0%", "Excess breaches": "0.0",
                                        "Closed": "#,##0", "Breached": "#,##0", "Z-score": "0.0"})
        si.conditional_formatting.add(f"G{r0 + 1}:G{end2}", FormulaRule(formula=[f"G{r0 + 1}>=1.15"], fill=fill(RED_)))
        si.conditional_formatting.add(f"G{r0 + 1}:G{end2}", FormulaRule(formula=[f"G{r0 + 1}<=0.85"], fill=fill(GREEN_)))
        si.cell(end2 + 1, 1, "Lift = group breach rate ÷ overall breach rate. Excess breaches = breaches above what the "
                "overall rate would predict for that group. Significant = |z| ≥ 1.96 (95% confidence the difference is not chance); "
                "only significant groups are named as drivers in the findings.").font = F(False, 8, "595959", True)
    else:
        si.cell(r0, 1, "Not enough closed tickets to rank drivers.").font = F(italic=True)
    for j, w in zip("DEFGHIJ", (11, 11, 12, 9, 12, 12, 12)):
        si.column_dimensions[j].width = max(si.column_dimensions[j].width or 0, w)

    # ---------------- breakdown sheets
    pos = 2
    for name, tab in breakdowns.items():
        s = wb.create_sheet(f"By {name}", pos); pos += 1
        t = tab.copy()
        if name == "Priority":
            t.insert(0, "SLA Target (days)", [m["targets_h"].get(p, np.nan) / m["per_day"] for p in t.index])
        title(s, f"SLA performance by {name.lower()}",
              ("Targets from the rulebook. " if name == "Priority" else "Sorted by ticket count. ")
              + f"Compliance = Met ÷ (Met + Breached). Colours vs target {m['target']:.0%}.")
        end = write_table(s, 4, t, BFMT, name)
        cc = get_column_letter(list(t.columns).index("Compliance %") + 2)
        add_compliance_format(s, f"{cc}5:{cc}{max(end, 5)}", m["target"], m["margin"])
        s.column_dimensions["A"].width = 34 if name != "Priority" else 14
        for j in range(2, 18):
            s.column_dimensions[get_column_letter(j)].width = 12
        s.freeze_panes = "B5"
    if monthly is not None and len(monthly):
        s = wb.create_sheet("Monthly Trend", pos); pos += 1
        title(s, "Monthly trend (by month raised)", "'Closed in Month' counts tickets by the month they were closed.")
        t = monthly[["Tickets", "Closed in Month", "Closed", "Met", "Breached", "Compliance %", "Median TAT (days)", "Open",
                     "Open Overdue"]].copy()
        t.index = [_mname(x) for x in t.index]
        end = write_table(s, 4, t, BFMT, "Month")
        add_compliance_format(s, f"G5:G{max(end, 5)}", m["target"], m["margin"])
        for j in range(1, 11):
            s.column_dimensions[get_column_letter(j)].width = 13

    # ---------------- action lists
    show = ["Ticket ID", "Created", "Due Date", "Closed", "Priority", "Category", "Location", "Assignee", "Status",
            "SLA Target (days)", "TAT (days)", "Days Open", "Overrun (days)", "Aging Bucket", "SLA Status"]
    s = wb.create_sheet("Open Overdue", pos); pos += 1
    title(s, "Open tickets past or near their SLA — act on these first",
          "Overdue first (largest overrun on top), then At Risk. On-hold tickets are listed last.")
    od = df[df["SLA Status"].isin(["Open - Overdue", "Open - At Risk", "Open - On Hold"])].copy()
    od["_o"] = od["SLA Status"].map({"Open - Overdue": 0, "Open - At Risk": 1, "Open - On Hold": 2})
    od = od.sort_values(["_o", "Overrun (days)", "Days Open"], ascending=[True, False, False])
    oc = [c for c in show if c not in ("Closed", "TAT (days)")]
    write_table(s, 4, od[oc].reset_index(drop=True), dfmt); _widths(s, oc)
    s = wb.create_sheet("Breaches", pos); pos += 1
    title(s, "Closed tickets that breached SLA", "Sorted by overrun (days beyond target).")
    bc = [c for c in show if c not in ("Days Open", "Aging Bucket")]
    bd_ = df[df["SLA Status"] == "Breached"].sort_values("Overrun (days)", ascending=False)
    write_table(s, 4, bd_[bc].reset_index(drop=True), dfmt); _widths(s, bc)
    wb.move_sheet("Ticket Detail", offset=pos - wb.sheetnames.index("Ticket Detail"))
    pos += 1

    # ---------------- cleaning log
    s = wb.create_sheet("Cleaning Log", pos); pos += 1
    title(s, "What the bot cleaned", f"{m['rows_loaded']:,} rows read → {m['rows']:,} rows kept. Nothing is removed without being listed here.")
    cl = pd.DataFrame(clog, columns=["Step", "Action", "Count", "Detail"]) if clog else pd.DataFrame(
        [("-", "No cleaning was needed", 0, "")], columns=["Step", "Action", "Count", "Detail"])
    end = write_table(s, 4, cl, {"Count": "#,##0"})
    for rr in range(5, end + 1):
        s.cell(rr, 2).alignment = Alignment(wrap_text=True); s.cell(rr, 4).alignment = Alignment(wrap_text=True)
    if removed:
        s.cell(end + 2, 1, "Rows removed during cleaning").font = F(True, 11, NAVY)
        write_table(s, end + 3, pd.DataFrame(removed, columns=["Source Row", "Reason", "First values in the row"]))
    for col_, w in zip("ABCD", (12, 60, 10, 70)):
        s.column_dimensions[col_].width = w

    # ---------------- data quality
    s = wb.create_sheet("Data Quality", pos); pos += 1
    title(s, "Data quality checks", "Errors stop a ticket from being scored; warnings are scored but should be fixed at source.")
    dqdf = pd.DataFrame(dq, columns=["idx", "Severity", "Issue"])
    if len(dqdf):
        cnt = dqdf.assign(Issue=dqdf["Issue"].str.replace(r"'[^']*'", "'…'", regex=True)).groupby(["Severity", "Issue"]).size()
        cnt = cnt.rename("Rows").reset_index().sort_values(["Severity", "Rows"], ascending=[True, False])
        end = write_table(s, 4, cnt.reset_index(drop=True), {"Rows": "#,##0"})
        r0 = end + 3
        s.cell(r0 - 1, 1, "Rows with issues").font = F(True, 11, NAVY)
        det = dqdf.merge(df[["Source Row", "Ticket ID"]], left_on="idx", right_index=True).drop(columns="idx")
        write_table(s, r0, det[["Source Row", "Ticket ID", "Severity", "Issue"]].sort_values("Source Row").reset_index(drop=True))
    else:
        s["A4"] = "No data quality issues found."; s["A4"].font = F(True, 11, "006100")
    for col_, w in zip("ABCD", (12, 22, 12, 75)):
        s.column_dimensions[col_].width = w

    # ---------------- rules applied
    s = wb.create_sheet("Rules Applied", pos)
    title(s, "Rules applied in this report", "Everything the bot decided, so the report can be audited and repeated.")
    rows = [("Input file", m["input"]), ("Rows read / kept", f"{m['rows_loaded']:,} / {m['rows']:,}"),
            ("Sheet used", m["sheet"] or "-")]
    rows += [(f"Column: {k}", v) for k, v in m["col_log"].items()]
    rows += [("Date style", m["day_first_how"]), ("As-of date", f"{m['as_of']:%d-%b-%Y %H:%M} (rule: {m['as_of_rule']})"),
             ("Clock", m["clock"]["desc"])]
    rows += [(f"Resolution target – {p}", f"{h / m['per_day']:g} {'working ' if m['clock']['mode'] == 'business_hours' else ''}days ({h:g} h)")
             for p, h in m["targets_h"].items()]
    if m["response_on"]:
        rows += [(f"Response target – {p}", f"{h:g} h") for p, h in m["resp_t"].items()]
    if m["has_matrix"]:
        rows += [("Impact x urgency matrix", "; ".join(f"{k.replace('|', ' impact / ')} urgency → {v}" for k, v in m["matrix"].items()))]
    rows += [("Default priority", m["default_p"]), ("Closed statuses", ", ".join(m["closed_statuses"])),
             ("Excluded statuses", ", ".join(m["excluded_statuses"])),
             ("On-hold (clock paused) statuses", ", ".join(m["paused_statuses"])),
             ("Keyword search in description", "yes" if m["kw_desc"] else "no"),
             ("Met rule", "Closed ticket with resolution time (less on-hold time) ≤ target"),
             ("Breached rule", "Closed ticket with resolution time > target"),
             ("Overdue rule", "Open ticket whose age at the as-of date > target"),
             ("At-risk rule", f"Open ticket that has used ≥ {m['at_risk']:.0%} of its target"),
             ("On-hold rule", "Open ticket in an on-hold status: clock paused, not counted as overdue"),
             ("Compliance", "Met ÷ (Met + Breached); open, excluded and data-issue tickets are not in the ratio"),
             ("RAG", f"GREEN ≥ {m['target']:.0%}; AMBER ≥ {m['target'] - m['margin']:.0%}; RED below"),
             ("Driver analysis", f"Groups with ≥ {m['min_n']} closed tickets; lift = group breach rate ÷ overall breach rate")]
    rows += [(f"Priority source – {k}", f"{v:,} tickets") for k, v in m["prio_count"].items()]
    header(s, 4, ["Rule / setting", "Value"])
    for i, (k, v) in enumerate(rows):
        a = s.cell(row=5 + i, column=1, value=k); a.font = F(True); a.border = BORDER
        b = s.cell(row=5 + i, column=2, value=clean(v)); b.font = F(); b.border = BORDER
        b.alignment = Alignment(wrap_text=True)
    s.column_dimensions["A"].width = 34; s.column_dimensions["B"].width = 100
    wb.move_sheet("Chart Data", offset=len(wb.sheetnames) - 1 - wb.sheetnames.index("Chart Data"))
    for sh in wb.worksheets:
        sh.page_setup.orientation = "landscape"; sh.page_setup.fitToWidth = 1; sh.page_setup.fitToHeight = 0
        sh.sheet_properties.pageSetUpPr.fitToPage = True
    try:
        wb.calculation.fullCalcOnLoad = True
    except AttributeError:
        pass
    wb.active = 0
    wb.save(path)


def _widths(ws, cols):
    w = {"Ticket ID": 14, "Created": 17, "Closed": 17, "Due Date": 17, "Responded": 17, "Priority": 10, "Category": 24,
         "Location": 28, "Assignee": 22, "Status": 14, "Status Group": 11, "SLA Status": 16, "Reason": 44,
         "Priority Rule": 22, "Priority (source)": 14, "Source Row": 9, "Aging Bucket": 10, "Response SLA": 16}
    for j, c in enumerate(cols, start=1):
        ws.column_dimensions[get_column_letter(j)].width = w.get(c, 12)
    ws.freeze_panes = "B5"


# ============================================================================ power bi kit
def write_powerbi_kit(out_path, df, overall, findings, drivers, dq, m):
    base = os.path.splitext(out_path)[0] + "_PowerBI"
    os.makedirs(base, exist_ok=True)
    st = df["SLA Status"].astype(str)

    def iso(s):
        return s.dt.strftime("%Y-%m-%d %H:%M:%S").where(s.notna(), "")

    def d_only(s):
        return s.dt.strftime("%Y-%m-%d").where(s.notna(), "")
    fact = pd.DataFrame({
        "TicketID": df["Ticket ID"], "SourceRow": df["Source Row"],
        "CreatedDateTime": iso(df["Created"]), "CreatedDate": d_only(df["Created"]),
        "ClosedDateTime": iso(df["Closed"]), "ClosedDate": d_only(df["Closed"]),
        "DueDateTime": iso(pd.to_datetime(df["Due Date"])),
        "Status": df["Status"].fillna(""), "StatusGroup": df["Status Group"],
        "Priority": df["Priority"], "PriorityOrder": df["Priority"].map(PRIO_ORDER).fillna(9).astype(int),
        "PriorityRule": df["Priority Rule"],
        "Category": df["Category"].fillna("(blank)"), "Location": df["Location"].fillna("(blank)"),
        "Assignee": df["Assignee"].fillna("(blank)"),
        "SLATargetHours": df["SLA Target (hours)"].round(4), "SLATargetDays": df["SLA Target (days)"].round(4),
        "TATDays": df["TAT (days)"].round(4), "DaysOpen": df["Days Open"].round(4), "OverrunDays": df["Overrun (days)"].round(4),
        "SLAStatus": st, "IsMet": (st == "Met").astype(int), "IsBreached": (st == "Breached").astype(int),
        "IsOpen": st.str.startswith("Open").astype(int), "IsOverdue": (st == "Open - Overdue").astype(int),
        "IsAtRisk": (st == "Open - At Risk").astype(int), "IsOnHold": (st == "Open - On Hold").astype(int),
        "IsExcluded": (st == "Excluded").astype(int), "IsDataIssue": (st == "Data issue").astype(int),
        "AgingBucket": df["Aging Bucket"].fillna(""),
        "AgingOrder": df["Aging Bucket"].map({"0-2 d": 1, "3-7 d": 2, "8-14 d": 3, "15-30 d": 4, "31-60 d": 5, "60+ d": 6}).fillna(0).astype(int),
        "CreatedWeekday": df["Created Weekday"].fillna(""),
        "CreatedWeekdayNo": df["Created"].dt.dayofweek.fillna(-1).astype(int) + 1,
        "CreatedShift": df["Created Shift"].fillna(""), "ResponseHours": pd.to_numeric(df["Response (hours)"], errors="coerce").round(3),
        "ResponseSLA": df["Response SLA"].fillna(""),
        "IsResponseMet": (df["Response SLA"] == "Met").astype(int), "IsResponseBreached": (df["Response SLA"] == "Breached").astype(int),
        "IsReopened": df["Reopened"].astype(bool).astype(int), "Reason": df["Reason"],
    })
    fact.to_csv(os.path.join(base, "Fact_Tickets.csv"), index=False, encoding="utf-8-sig")
    dmin = min([x for x in (df["Created"].min(), df["Closed"].min()) if not pd.isna(x)] or [pd.Timestamp.now()]).normalize()
    dmax = max([x for x in (df["Created"].max(), df["Closed"].max(), m["as_of"]) if not pd.isna(x)]).normalize()
    dates = pd.date_range(dmin.replace(day=1), dmax + pd.offsets.MonthEnd(0), freq="D")
    dim_date = pd.DataFrame({"Date": dates.strftime("%Y-%m-%d"), "Year": dates.year, "Quarter": "Q" + dates.quarter.astype(str),
                             "MonthNo": dates.month, "Month": dates.strftime("%b"), "YearMonth": dates.strftime("%Y-%m"),
                             "MonthStart": dates.to_period("M").to_timestamp().strftime("%Y-%m-%d"),
                             "WeekdayNo": dates.dayofweek + 1, "Weekday": dates.strftime("%a"),
                             "IsWeekend": (dates.dayofweek >= 5).astype(int)})
    dim_date.to_csv(os.path.join(base, "Dim_Date.csv"), index=False, encoding="utf-8-sig")
    pri = sorted(set(m["targets_h"]) | set(df["Priority"].dropna()), key=lambda p: PRIO_ORDER.get(p, 9))
    pd.DataFrame({"Priority": pri, "PriorityOrder": [PRIO_ORDER.get(p, 9) for p in pri],
                  "TargetHours": [m["targets_h"].get(p) for p in pri],
                  "TargetDays": [(m["targets_h"].get(p) or np.nan) / m["per_day"] for p in pri],
                  "ResponseTargetHours": [m["resp_t"].get(p) for p in pri]}).to_csv(
        os.path.join(base, "Dim_Priority.csv"), index=False, encoding="utf-8-sig")
    pd.DataFrame(findings).to_csv(os.path.join(base, "Insights.csv"), index_label="Order", encoding="utf-8-sig")
    if drivers is not None and len(drivers):
        drivers.to_csv(os.path.join(base, "Drivers.csv"), index=False, encoding="utf-8-sig")
    dqdf = pd.DataFrame(dq, columns=["idx", "Severity", "Issue"])
    dqdf = dqdf.merge(df[["Source Row", "Ticket ID"]], left_on="idx", right_index=True).drop(columns="idx") if len(dqdf) else \
        pd.DataFrame(columns=["Severity", "Issue", "Source Row", "Ticket ID"])
    dqdf.to_csv(os.path.join(base, "Data_Quality.csv"), index=False, encoding="utf-8-sig")

    folder = os.path.abspath(base) + os.sep
    t, mg = m["target"], m["margin"]
    measures = (f"// ===== SLA Report Bot v{VERSION} - DAX measures (already inside SLA_Dashboard.pbip) =====\n"
                "// Only needed if you build your own report: Fact_Tickets > New measure > paste one line.\n\n"
                + "\n".join(f"{n} = {e.format(target=t, margin=mg)}" for n, e, _ in PBI_MEASURES) + "\n")
    open(os.path.join(base, "Measures.dax"), "w", encoding="utf-8").write(measures)

    def m_query(name, types):
        tl = ", ".join(f'{{"{c}", {ty}}}' for c, ty in types)
        return (f'// Query: {name}\nlet\n    FolderPath = "{folder}",\n'
                f'    Source = Csv.Document(File.Contents(FolderPath & "{name}.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),\n'
                f'    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),\n'
                f'    Typed = Table.TransformColumnTypes(Promoted, {{{tl}}}, "en-US")\nin\n    Typed\n')
    num = "type number"; txt = "type text"; i64 = "Int64.Type"; dtm = "type datetime"; dte = "type date"
    fact_types = [(c, txt) for c in fact.columns]
    tmap = {"SourceRow": i64, "CreatedDateTime": dtm, "CreatedDate": dte, "ClosedDateTime": dtm, "ClosedDate": dte,
            "DueDateTime": dtm, "PriorityOrder": i64, "SLATargetHours": num, "SLATargetDays": num, "TATDays": num,
            "DaysOpen": num, "OverrunDays": num, "ResponseHours": num}
    fact_types = [(c, tmap.get(c, i64 if c.startswith("Is") else txt)) for c in fact.columns]
    pq = ("// SLA Report Bot - Power Query (M). In Power BI: Home > Transform data > New Source > Blank Query >\n"
          "// Advanced Editor > paste ONE query, then rename the query to the name shown on its first line.\n"
          f"// The folder path below was written for you; change it only if you move this folder.\n\n"
          + m_query("Fact_Tickets", fact_types) + "\n"
          + m_query("Dim_Date", [("Date", dte), ("Year", i64), ("Quarter", txt), ("MonthNo", i64), ("Month", txt),
                                 ("YearMonth", txt), ("MonthStart", dte), ("WeekdayNo", i64), ("Weekday", txt), ("IsWeekend", i64)]) + "\n"
          + m_query("Dim_Priority", [("Priority", txt), ("PriorityOrder", i64), ("TargetHours", num), ("TargetDays", num),
                                     ("ResponseTargetHours", num)]) + "\n"
          + m_query("Insights", [("Order", i64), ("Type", txt), ("Finding", txt), ("Suggested action", txt)]))
    open(os.path.join(base, "PowerQuery.m"), "w", encoding="utf-8").write(pq)
    theme = {"name": "SLA Report Bot", "dataColors": ["#1F3864", "#2E75B6", "#70AD47", "#C00000", "#FFC000", "#ED7D31",
                                                      "#A5A5A5", "#5B9BD5", "#264478", "#9E480E"],
             "background": "#FFFFFF", "foreground": "#1F3864", "tableAccent": "#2E75B6",
             "good": "#2E7D32", "neutral": "#F9A825", "bad": "#C62828", "maximum": "#1F3864", "center": "#F9A825",
             "minimum": "#C62828",
             "textClasses": {"title": {"fontFace": "Segoe UI Semibold", "fontSize": 14, "color": "#1F3864"},
                             "callout": {"fontFace": "Segoe UI Semibold", "fontSize": 28, "color": "#1F3864"},
                             "label": {"fontFace": "Segoe UI", "fontSize": 10, "color": "#404040"}}}
    json.dump(theme, open(os.path.join(base, "SLA_Theme.json"), "w", encoding="utf-8"), indent=2)
    guide = f"""# Power BI dashboard

Folder: `{folder}`
Data: {m['rows']:,} tickets · as of {m['as_of']:%d-%b-%Y} · compliance {overall['Compliance %']:.1%} ({m['rag']})

## Quick way (ready-made dashboard)
1. Double-click **`SLA_Dashboard.pbip`** (Power BI Desktop opens it; model, relationships, 30 measures and
   4 pages are already built: Overview, Why, Backlog, Data quality).
2. Click **Home → Refresh** once to load the CSVs. If you moved this folder, first go to
   **Home → Transform data → Edit parameters** and set *DataFolder* to the new folder (ending with a backslash).
3. Optional: **View → Themes → Browse for themes → `SLA_Theme.json`**.
4. **File → Save as → .pbix** if you want a single file to share.

## Manual way (build your own) 
### 1. Load the data
Power BI Desktop → **Get data → Text/CSV** → load `Fact_Tickets.csv`, `Dim_Date.csv`, `Dim_Priority.csv`, `Insights.csv`
(and `Drivers.csv`, `Data_Quality.csv` if you want those pages).
For exact column types, use the queries in `PowerQuery.m` instead (Blank Query → Advanced Editor → paste).

### 2. Model (Model view)
- `Fact_Tickets[CreatedDate]` → `Dim_Date[Date]` (many-to-one, **active**)
- `Fact_Tickets[ClosedDate]` → `Dim_Date[Date]` (many-to-one, **inactive**; used by *Tickets Closed* measure)
- `Fact_Tickets[Priority]` → `Dim_Priority[Priority]` (many-to-one)
- Select `Dim_Date` → **Mark as date table** → column `Date`.
- Sort `Dim_Date[Month]` by `MonthNo`, `Dim_Date[Weekday]` by `WeekdayNo`, `Fact_Tickets[Priority]` by `PriorityOrder`.

### 3. Measures and theme
- Paste each measure from `Measures.dax` (Fact_Tickets → New measure).
- Format: `SLA Compliance %`, `Breach Rate %`, `Share of Breaches %`, `Response Compliance %` as Percentage (1 decimal).
- View → Themes → Browse for themes → `SLA_Theme.json`.

### 4. Pages
**Page 1 – Overview (what happened)**
- Cards: SLA Compliance %, SLA RAG (conditional font colour = field value `RAG Colour`), Tickets in Scope, Breached, Open Overdue, Median TAT (days)
- Line + clustered column: X = `Dim_Date[YearMonth]`; columns = Tickets Raised, Tickets Closed (by close date); line = SLA Compliance %
- Bar: Y = `Fact_Tickets[Priority]`, X = SLA Compliance %; add constant line at {t:.0%}
- Donut: Legend = `SLAStatus`, Values = count of TicketID
- Slicers: `Dim_Date[YearMonth]`, Priority, Location, Category

**Page 2 – Why (drivers)**
- Table: Category | Closed Scored | Breached | Breach Rate % | Breach Lift | Excess Breaches (sort by Excess Breaches ↓; conditional colour on Breach Lift)
- Same table for Location and Assignee (or one table with a field parameter)
- Matrix: rows = `CreatedWeekday`, columns = Priority, values = Breach Rate %
- Table from `Insights`: Type | Finding | Suggested action (filter Type = "Why")

**Page 3 – Backlog (act now)**
- Cards: Open Tickets, Open Overdue, Open At Risk, Open On Hold
- Stacked column: X = `AgingBucket`, Legend = `SLAStatus`, Value = Open Tickets
- Table: TicketID, Priority, Category, Location, Assignee, DueDateTime, DaysOpen, OverrunDays, SLAStatus; filter IsOpen = 1; sort OverrunDays ↓

**Page 4 – Data quality**
- Table from `Data_Quality.csv`: Severity | Issue | count of Source Row; detail table below.

### 5. Refresh next month
Run the bot on the new file with `--out` pointing to the same report name (or copy the new CSVs into this folder), then **Refresh** in Power BI.
"""
    open(os.path.join(base, "BUILD_DASHBOARD.md"), "w", encoding="utf-8").write(guide)
    write_pbip(base, list(fact.columns), m, overall)
    return base


# ============================================================================ power bi project (.pbip)
PBI_MEASURES = [  # (name, DAX, format)
    ("Tickets", "COUNTROWS ( Fact_Tickets )", "#,0"),
    ("Tickets in Scope", "CALCULATE ( COUNTROWS ( Fact_Tickets ), Fact_Tickets[IsExcluded] = 0 )", "#,0"),
    ("Met", "SUM ( Fact_Tickets[IsMet] )", "#,0"),
    ("Breached", "SUM ( Fact_Tickets[IsBreached] )", "#,0"),
    ("Closed Scored", "[Met] + [Breached]", "#,0"),
    ("SLA Compliance %", "DIVIDE ( [Met], [Closed Scored] )", "0.0%"),
    ("Compliance Target", "{target}", "0%"),
    ("SLA RAG", 'VAR c = [SLA Compliance %] RETURN SWITCH ( TRUE (), ISBLANK ( c ), "No data", c >= [Compliance Target], "GREEN", '
                'c >= [Compliance Target] - {margin}, "AMBER", "RED" )', None),
    ("RAG Colour", 'SWITCH ( [SLA RAG], "GREEN", "#2E7D32", "AMBER", "#F9A825", "RED", "#C62828", "#9E9E9E" )', None),
    ("Breach Rate %", "DIVIDE ( [Breached], [Closed Scored] )", "0.0%"),
    ("Open Tickets", "SUM ( Fact_Tickets[IsOpen] )", "#,0"),
    ("Open Overdue", "SUM ( Fact_Tickets[IsOverdue] )", "#,0"),
    ("Open At Risk", "SUM ( Fact_Tickets[IsAtRisk] )", "#,0"),
    ("Open On Hold", "SUM ( Fact_Tickets[IsOnHold] )", "#,0"),
    ("Data Issues", "SUM ( Fact_Tickets[IsDataIssue] )", "#,0"),
    ("Avg TAT (days)", "AVERAGE ( Fact_Tickets[TATDays] )", "0.0"),
    ("Median TAT (days)", "MEDIAN ( Fact_Tickets[TATDays] )", "0.0"),
    ("P90 TAT (days)", "PERCENTILEX.INC ( FILTER ( Fact_Tickets, NOT ISBLANK ( Fact_Tickets[TATDays] ) ), Fact_Tickets[TATDays], 0.9 )", "0.0"),
    ("Avg Overrun (days)", "CALCULATE ( AVERAGE ( Fact_Tickets[OverrunDays] ), Fact_Tickets[IsBreached] = 1 )", "0.0"),
    ("Days Overdue", "CALCULATE ( SUM ( Fact_Tickets[OverrunDays] ), Fact_Tickets[IsOverdue] = 1 )", "0.0"),
    ("Expected Breaches", "[Closed Scored] * CALCULATE ( [Breach Rate %], ALLSELECTED () )", "0.0"),
    ("Excess Breaches", "[Breached] - [Expected Breaches]", "0.0"),
    ("Breach Lift", "DIVIDE ( [Breach Rate %], CALCULATE ( [Breach Rate %], ALLSELECTED () ) )", "0.00x"),
    ("Share of Breaches %", "DIVIDE ( [Breached], CALCULATE ( [Breached], ALLSELECTED () ) )", "0.0%"),
    ("Compliance Prev Month", "CALCULATE ( [SLA Compliance %], DATEADD ( Dim_Date[Date], -1, MONTH ) )", "0.0%"),
    ("Compliance MoM Change", "IF ( ISBLANK ( [Compliance Prev Month] ), BLANK (), [SLA Compliance %] - [Compliance Prev Month] )", "+0.0%;-0.0%;0.0%"),
    ("Tickets Raised", "[Tickets in Scope]", "#,0"),
    ("Tickets Closed", "CALCULATE ( COUNTROWS ( Fact_Tickets ), USERELATIONSHIP ( Fact_Tickets[ClosedDate], Dim_Date[Date] ), "
                       "Fact_Tickets[IsExcluded] = 0, NOT ISBLANK ( Fact_Tickets[ClosedDate] ) )", "#,0"),
    ("Response Compliance %", "DIVIDE ( SUM ( Fact_Tickets[IsResponseMet] ), SUM ( Fact_Tickets[IsResponseMet] ) + SUM ( Fact_Tickets[IsResponseBreached] ) )", "0.0%"),
    ("Reopen Rate %", "DIVIDE ( SUM ( Fact_Tickets[IsReopened] ), [Closed Scored] )", "0.0%"),
]
PBI_TYPES = {"text": ("string", "type text"), "int": ("int64", "Int64.Type"), "num": ("double", "type number"),
             "date": ("dateTime", "type date"), "datetime": ("dateTime", "type datetime")}


def _pbi_tables(fact_cols, has_drivers):
    t = {}

    def kind(c):
        if c in ("CreatedDate", "ClosedDate"):
            return "date"
        if c.endswith("DateTime"):
            return "datetime"
        if c in ("SourceRow", "PriorityOrder", "CreatedWeekdayNo", "AgingOrder") or c.startswith("Is"):
            return "int"
        if c in ("SLATargetHours", "SLATargetDays", "TATDays", "DaysOpen", "OverrunDays", "ResponseHours"):
            return "num"
        return "text"
    t["Fact_Tickets"] = [(c, kind(c)) for c in fact_cols]
    t["Dim_Date"] = [("Date", "date"), ("Year", "int"), ("Quarter", "text"), ("MonthNo", "int"), ("Month", "text"),
                     ("YearMonth", "text"), ("MonthStart", "date"), ("WeekdayNo", "int"), ("Weekday", "text"), ("IsWeekend", "int")]
    t["Dim_Priority"] = [("Priority", "text"), ("PriorityOrder", "int"), ("TargetHours", "num"), ("TargetDays", "num"),
                         ("ResponseTargetHours", "num")]
    t["Insights"] = [("Order", "int"), ("Type", "text"), ("Finding", "text"), ("Suggested action", "text")]
    t["Data_Quality"] = [("Severity", "text"), ("Issue", "text"), ("Source Row", "int"), ("Ticket ID", "text")]
    return t


def _m_expr(table, cols):
    types = ", ".join(f'{{"{c}", {PBI_TYPES[k][1]}}}' for c, k in cols)
    return ["let",
            f'    Source = Csv.Document(File.Contents(DataFolder & "{table}.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),',
            "    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),",
            '    Blanks = Table.ReplaceValue(Promoted, "", null, Replacer.ReplaceValue, Table.ColumnNames(Promoted)),',
            f'    Typed = Table.TransformColumnTypes(Blanks, {{{types}}}, "en-US")',
            "in", "    Typed"]


def _model_bim(folder, tables, m):
    sort_by = {("Fact_Tickets", "Priority"): "PriorityOrder", ("Fact_Tickets", "CreatedWeekday"): "CreatedWeekdayNo",
               ("Fact_Tickets", "AgingBucket"): "AgingOrder", ("Dim_Date", "Month"): "MonthNo",
               ("Dim_Date", "Weekday"): "WeekdayNo", ("Dim_Priority", "Priority"): "PriorityOrder"}
    fmt = {"date": "yyyy-mm-dd", "datetime": "yyyy-mm-dd hh:nn", "num": "0.00", "int": "0"}
    out = []
    for tname, cols in tables.items():
        cdefs = []
        for c, k in cols:
            d = {"name": c, "dataType": PBI_TYPES[k][0], "sourceColumn": c, "summarizeBy": "none", "lineageTag": _uid()}
            if k in fmt:
                d["formatString"] = fmt[k]
            if (tname, c) in sort_by:
                d["sortByColumn"] = sort_by[(tname, c)]
            if tname == "Dim_Date" and c == "Date":
                d["isKey"] = True
            cdefs.append(d)
        td = {"name": tname, "lineageTag": _uid(), "columns": cdefs,
              "partitions": [{"name": tname, "mode": "import", "source": {"type": "m", "expression": _m_expr(tname, cols)}}]}
        if tname == "Dim_Date":
            td["dataCategory"] = "Time"
        if tname == "Fact_Tickets":
            td["measures"] = [{"name": n, "expression": e.format(target=m["target"], margin=m["margin"]), "lineageTag": _uid(),
                               **({"formatString": f} if f else {})} for n, e, f in PBI_MEASURES]
        out.append(td)
    rel = [("Fact_Tickets", "CreatedDate", "Dim_Date", "Date", True), ("Fact_Tickets", "ClosedDate", "Dim_Date", "Date", False),
           ("Fact_Tickets", "Priority", "Dim_Priority", "Priority", True)]
    return {"compatibilityLevel": 1567, "model": {
        "culture": "en-US", "defaultPowerBIDataSourceVersion": "powerBI_V3", "sourceQueryCulture": "en-US",
        "dataAccessOptions": {"legacyRedirects": True, "returnErrorValuesAsNull": True},
        "tables": out,
        "relationships": [dict(name=_uid(), fromTable=a, fromColumn=b, toTable=c, toColumn=d, **({} if act else {"isActive": False}))
                          for a, b, c, d, act in rel],
        "expressions": [{"name": "DataFolder", "kind": "m", "lineageTag": _uid(),
                         "expression": json.dumps(folder) + ' meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]'}],
        "annotations": [{"name": "PBI_QueryOrder", "value": json.dumps(["DataFolder"] + list(tables))},
                        {"name": "__PBI_TimeIntelligenceEnabled", "value": "0"},
                        {"name": "PBIDesktopVersion", "value": "2.130"}]}}


def _uid():
    import uuid
    return str(uuid.uuid4())


def _visual(vtype, pos, z, roles=None, title=None, order=None, objects=None):
    """roles: {role: [("m"|"c", table, field), ...]}; order: ("m"|"c", table, field, desc)."""
    x, y, w, h = pos
    aliases, frm, sel, proj = {}, [], [], {}

    def src(table):
        if table not in aliases:
            aliases[table] = f"t{len(aliases)}"
            frm.append({"Name": aliases[table], "Entity": table, "Type": 0})
        return aliases[table]

    def expr(kind, table, field):
        key = "Measure" if kind == "m" else "Column"
        return {key: {"Expression": {"SourceRef": {"Source": src(table)}}, "Property": field}}
    for role, fields in (roles or {}).items():
        proj[role] = []
        for kind, table, field in fields:
            ref = f"{table}.{field}"
            if not any(s["Name"] == ref for s in sel):
                sel.append({**expr(kind, table, field), "Name": ref, "NativeReferenceName": field})
            proj[role].append({"queryRef": ref, **({"active": True} if role in ("Category", "Rows") and vtype != "tableEx" else {})})
    sv = {"visualType": vtype, "drillFilterOtherVisuals": True}
    if roles:
        sv["projections"] = proj
        q = {"Version": 2, "From": frm, "Select": sel}
        if order:
            q["OrderBy"] = [{"Direction": 2 if order[3] else 1, "Expression": expr(*order[:3])}]
        sv["prototypeQuery"] = q
    lit = lambda v: {"expr": {"Literal": {"Value": v}}}
    vco = {}
    if title:
        vco["title"] = [{"properties": {"show": lit("true"), "text": lit("'" + title.replace("'", "''") + "'")}}]
    if vtype != "textbox":
        vco["border"] = [{"properties": {"show": lit("true"), "color": {"solid": {"color": lit("'#D9D9D9'")}}, "radius": lit("6D")}}]
        vco["dropShadow"] = [{"properties": {"show": lit("false")}}]
    sv["vcObjects"] = vco
    if objects:
        sv["objects"] = objects
    cfg = {"name": _uid().replace("-", "")[:20], "layouts": [{"id": 0, "position": {"x": x, "y": y, "z": z, "width": w, "height": h}}],
           "singleVisual": sv}
    return {"x": x, "y": y, "z": z, "width": w, "height": h, "config": json.dumps(cfg), "filters": "[]"}


def _textbox(text, pos, z, size="18pt", bold=True, color="#1F3864"):
    obj = {"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": text, "textStyle": {
        "fontWeight": "bold" if bold else "normal", "fontSize": size, "color": color}}]}]}}]}
    return _visual("textbox", pos, z, objects=obj)


def _report_json(m, overall):
    F, D, I, Q = "Fact_Tickets", "Dim_Date", "Insights", "Data_Quality"
    M = lambda n: ("m", F, n)
    C = lambda n, t=F: ("c", t, n)
    card_font = {"labels": [{"properties": {"fontSize": {"expr": {"Literal": {"Value": "24D"}}},
                                            "color": {"solid": {"color": {"expr": {"Literal": {"Value": "'#1F3864'"}}}}}}}]}
    sub = (f"As of {m['as_of']:%d %b %Y} · {m['rows']:,} tickets · target {m['target']:.0%} · "
           f"generated by SLA Report Bot v{VERSION}")
    pages = []
    z = iter(range(0, 100000, 1000))
    v = [_textbox(m["title"] + (f" — {m['org']}" if m["org"] else ""), (20, 8, 900, 40), next(z)),
         _textbox(sub, (20, 44, 900, 24), next(z), "10pt", False, "#595959")]
    cards = ["SLA Compliance %", "SLA RAG", "Tickets in Scope", "Breached", "Open Overdue", "Median TAT (days)"]
    for i, n in enumerate(cards):
        v.append(_visual("card", (20 + i * 208, 76, 198, 100), next(z), {"Values": [M(n)]}, title=n, objects=card_font))
    v.append(_visual("lineClusteredColumnComboChart", (20, 186, 620, 270), next(z),
                     {"Category": [C("YearMonth", D)], "Y": [M("Tickets Raised"), M("Tickets Closed")], "Y2": [M("SLA Compliance %")]},
                     title="Monthly volume and SLA compliance"))
    v.append(_visual("clusteredBarChart", (650, 186, 610, 270), next(z), {"Category": [C("Priority")], "Y": [M("SLA Compliance %")]},
                     title="SLA compliance by priority"))
    v.append(_visual("donutChart", (20, 466, 400, 240), next(z), {"Category": [C("SLAStatus")], "Y": [M("Tickets")]},
                     title="Where every ticket stands"))
    for i, (fld, tbl, ttl) in enumerate([("YearMonth", D, "Month"), ("Location", F, "Location"), ("Category", F, "Category")]):
        v.append(_visual("slicer", (430 + i * 280, 466, 270, 240), next(z), {"Values": [C(fld, tbl)]}, title=ttl))
    pages.append(("Overview", v))

    z = iter(range(0, 100000, 1000))
    drv = [M("Closed Scored"), M("Breached"), M("Breach Rate %"), M("Breach Lift"), M("Excess Breaches")]
    v = [_textbox("Why: what drives the breaches", (20, 8, 900, 40), next(z)),
         _textbox("Lift > 1 = breaches more than average. Excess breaches = breaches above what the overall rate predicts. "
                  "Sorted by excess breaches.", (20, 44, 1200, 24), next(z), "10pt", False, "#595959")]
    v.append(_visual("tableEx", (20, 76, 620, 300), next(z), {"Values": [C("Category")] + drv}, title="By category",
                     order=("m", F, "Excess Breaches", True)))
    v.append(_visual("tableEx", (650, 76, 610, 300), next(z), {"Values": [C("Location")] + drv}, title="By location",
                     order=("m", F, "Excess Breaches", True)))
    v.append(_visual("tableEx", (20, 386, 620, 320), next(z), {"Values": [C("Assignee")] + drv}, title="By assignee",
                     order=("m", F, "Excess Breaches", True)))
    v.append(_visual("pivotTable", (650, 386, 610, 150), next(z),
                     {"Rows": [C("CreatedWeekday")], "Columns": [C("Priority")], "Values": [M("Breach Rate %")]},
                     title="Breach rate by weekday raised and priority"))
    v.append(_visual("tableEx", (650, 546, 610, 160), next(z),
                     {"Values": [C("Type", I), C("Finding", I), C("Suggested action", I)]}, title="Findings and actions",
                     order=("c", I, "Order", False)))
    pages.append(("Why", v))

    z = iter(range(0, 100000, 1000))
    v = [_textbox("Backlog: act on these first", (20, 8, 900, 40), next(z))]
    for i, n in enumerate(["Open Tickets", "Open Overdue", "Open At Risk", "Open On Hold"]):
        v.append(_visual("card", (20 + i * 312, 56, 302, 100), next(z), {"Values": [M(n)]}, title=n, objects=card_font))
    v.append(_visual("columnChart", (20, 166, 500, 540), next(z),
                     {"Category": [C("AgingBucket")], "Series": [C("SLAStatus")], "Y": [M("Open Tickets")]},
                     title="Open backlog by age"))
    v.append(_visual("tableEx", (530, 166, 730, 540), next(z),
                     {"Values": [C("TicketID"), C("Priority"), C("Category"), C("Location"), C("Assignee"), C("DueDateTime"),
                                 M("Days Overdue")]}, title="Overdue tickets (most overdue first)",
                     order=("m", F, "Days Overdue", True)))
    pages.append(("Backlog", v))

    z = iter(range(0, 100000, 1000))
    v = [_textbox("Data quality", (20, 8, 900, 40), next(z)),
         _visual("card", (20, 56, 300, 100), next(z), {"Values": [M("Data Issues")]}, title="Tickets not scored", objects=card_font),
         _visual("tableEx", (20, 166, 1240, 540), next(z),
                 {"Values": [C("Source Row", Q), C("Ticket ID", Q), C("Severity", Q), C("Issue", Q)]}, title="Rows with issues",
                 order=("c", Q, "Source Row", False))]
    pages.append(("Data quality", v))

    sections = [{"name": "ReportSection" + _uid().replace("-", "")[:16], "displayName": name, "displayOption": 1,
                 "width": 1280, "height": 720, "filters": "[]", "config": "{}", "visualContainers": vis}
                for name, vis in pages]
    cfg = {"version": "5.59", "themeCollection": {}, "activeSectionIndex": 0, "defaultDrillFilterOtherVisuals": True,
           "linguisticSchemaSyncVersion": 0, "objects": {}}
    return {"config": json.dumps(cfg), "layoutOptimization": 0, "resourcePackages": [], "sections": sections}


def write_pbip(base, fact_cols, m, overall):
    """Power BI project: double-click SLA_Dashboard.pbip, then Home > Refresh."""
    name = "SLA_Dashboard"
    folder = os.path.abspath(base) + os.sep
    sm, rp = os.path.join(base, f"{name}.SemanticModel"), os.path.join(base, f"{name}.Report")
    os.makedirs(sm, exist_ok=True); os.makedirs(rp, exist_ok=True)
    plat = lambda typ: {"$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
                        "metadata": {"type": typ, "displayName": name}, "config": {"version": "2.0", "logicalId": _uid()}}
    w = lambda p, obj: open(p, "w", encoding="utf-8").write(json.dumps(obj, indent=2))
    w(os.path.join(base, f"{name}.pbip"), {"version": "1.0", "artifacts": [{"report": {"path": f"{name}.Report"}}],
                                           "settings": {"enableAutoRecovery": True}})
    w(os.path.join(sm, ".platform"), plat("SemanticModel"))
    w(os.path.join(sm, "definition.pbism"), {"version": "1.0", "settings": {}})
    w(os.path.join(sm, "model.bim"), _model_bim(folder, _pbi_tables(fact_cols, False), m))
    w(os.path.join(rp, ".platform"), plat("Report"))
    w(os.path.join(rp, "definition.pbir"), {"version": "1.0", "datasetReference": {"byPath": {"path": f"../{name}.SemanticModel"},
                                                                                     "byConnection": None}})
    w(os.path.join(rp, "report.json"), _report_json(m, overall))
    open(os.path.join(base, ".gitignore"), "w").write("**/.pbi/localSettings.json\n**/.pbi/cache.abf\n")
    return os.path.join(base, f"{name}.pbip")


# ============================================================================ cli
def main():
    ap = argparse.ArgumentParser(description="SLA Report Bot: turns any ticket file into a cleaned, rule-based SLA report.")
    ap.add_argument("input", nargs="?", help="CSV / Excel file with tickets")
    ap.add_argument("--rules", help="rules JSON (default: sla_rules.json next to this script)")
    ap.add_argument("--out", help="output .xlsx path")
    ap.add_argument("--as-of", help="override the as-of date: 2026-11-25, 'today' or 'latest'")
    ap.add_argument("--no-powerbi", action="store_true", help="skip the Power BI kit")
    a = ap.parse_args()
    if not a.input:
        a.input = input("Path to your ticket file (CSV or Excel): ").strip().strip('"')
    if not os.path.exists(a.input):
        sys.exit(f"File not found: {a.input}")
    rules, rp = load_rules(a.rules)
    print(f"SLA Report Bot v{VERSION}\n  input : {a.input}\n  rules : {rp}")
    res = run(a.input, rules, a.as_of, a.out, powerbi=not a.no_powerbi)
    c = res["overall"]["Compliance %"]
    m = res["meta"]
    print(f"\n  Rows read {m['rows_loaded']:,} -> kept {m['rows']:,} ({m['removed']:,} junk rows removed)")
    print(f"  SLA compliance: {'no closed tickets yet' if pd.isna(c) else f'{c:.1%}'}  ->  {res['rag']}")
    for f_ in res["findings"]:
        print(f"  - [{f_['Type']}] {f_['Finding']}")
    print(f"\n  Report saved : {res['out']}")
    if res["powerbi"]:
        print(f"  Power BI kit : {res['powerbi']}")


if __name__ == "__main__":
    main()
