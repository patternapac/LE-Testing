#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Rebuilds the Life Extension GMV dashboard HTML from Haley's OneDrive ops
fill-in workbook, and writes the finished page to OUT_PATH.

Usage:
    python3 build_dashboard.py <template.html> <out.html>

The template is the checked-in demo.html-derived page that contains the
placeholder line:
    var BUILD_META = {"generatedAt":"__PENDING__","sourceNote":"__PENDING__"};
    var REAL_RECORDS = [];
This script replaces exactly that line with the real, freshly-fetched data.

TEST VERSION: besides GMV this build also reads the daily refund amount
(每日退款金额) block and the net sales (每日净销售达成) block from 每日填报, so the
page can show Net Sales and Return Rate (refunds / GMV). Target sheets are
still never parsed or exposed.
"""
import os
import sys
import json
import re
import subprocess
import datetime as dt

import openpyxl

# The OneDrive share link is read from an environment variable (ONEDRIVE_URL),
# never hardcoded here, since this file lives in a public repo. In GitHub
# Actions it's injected from a repository secret; the file itself can never
# leak the sheet's private net-sales/target data.
SHARE_URL = os.environ.get("ONEDRIVE_URL")
SHEET_NAME = "每日填报"
FIRST_DATE_COL = 2  # column B

# Block locations are found by their title in column A (so inserted rows don't
# break anything). The fixed rows below are only a fallback if a title can't be
# found: (date row, first channel row, last channel row).
BLOCKS = {
    # key: (title keyword, must-not-contain keyword, fallback rows, record-field prefix)
    "gmv":    ("GMV",   "目标", (4, 5, 14),   ""),
    "refund": ("退款",  "目标", (18, 19, 28), "rf_"),
    "net":    ("净销售", "目标", (33, 34, 43), "ns_"),
}

# sheet channel label (col A) -> (subchannel key, group key) -- must match
# the SUBCHANNELS list in the dashboard HTML.
CHANNEL_MAP = {
    "天猫旗舰店": "tmall_flagship",
    "AliHealth": "tmall_alihealth",
    "TDI": "tmall_tdi",
    "京东自营": "jd_self",
    "京东POP": "jd_pop",
    "抖音": "douyin",
    "小红书": "red",
    "唯品会": "vip",
    "拼多多": "pdd",
    "分销": "b2b",
}

EXCEL_EPOCH = dt.datetime(1899, 12, 30)


def excel_serial_to_iso(serial):
    return (EXCEL_EPOCH + dt.timedelta(days=int(serial))).strftime("%Y-%m-%d")


def cell_to_iso_date(value):
    """Return an ISO date string if `value` is a date/datetime or a legacy
    Excel serial number, else None (e.g. a "9月汇总" summary-column label)."""
    if isinstance(value, (dt.datetime, dt.date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # only plausible date serials (2009-2064); ordinary amounts in a title
        # row must not be mistaken for dates
        if 40000 <= value <= 60000:
            return excel_serial_to_iso(value)
    return None


def download_workbook(dest_path):
    if not SHARE_URL:
        raise RuntimeError("ONEDRIVE_URL environment variable is not set")
    # Strip stray spaces/newlines that sneak in when the link is pasted into a Secret.
    base = SHARE_URL.strip().strip('"').strip("'")
    # SharePoint anonymous links normally already carry "?e=..."; add download=1 with the right separator.
    sep = "&" if "?" in base else "?"
    url = base + sep + "download=1"
    print(f"[download] link length={len(base)}, has '?'={'?' in base}, starts with https={base.startswith('https://')}")
    # NOTE: SharePoint's anonymous-link flow issues a "tenantanon" auth cookie
    # on the first redirect and requires it to be replayed on the next hop,
    # so the curl cookie engine must be explicitly enabled (-b/-c).
    cookie_jar = dest_path + ".cookies"
    subprocess.run(
        ["curl", "-sS", "-L", "-b", cookie_jar, "-c", cookie_jar, "-o", dest_path, url],
        check=True,
    )
    check_is_xlsx(dest_path)


def check_is_xlsx(path):
    """An .xlsx is a zip file. If what we downloaded isn't one, say what it was
    (without printing the link) so the cause is obvious in the Actions log."""
    size = os.path.getsize(path)
    with open(path, "rb") as f:
        head = f.read(4)
    if head[:2] == b"PK":
        print(f"[download] OK: got a zip/xlsx file, {size:,} bytes")
        return
    with open(path, "rb") as f:
        raw = f.read(20000)
    text = raw.decode("utf-8", errors="replace")
    title = re.search(r"<title[^>]*>(.*?)</title>", text, re.I | re.S)
    visible = re.sub(r"<script.*?</script>|<style.*?</style>", " ", text, flags=re.S | re.I)
    visible = re.sub(r"<[^>]+>", " ", visible)
    visible = re.sub(r"\s+", " ", visible)
    visible = re.sub(r"https?://\S+", "<url>", visible).strip()[:300]
    print(f"[download] NOT an xlsx: {size:,} bytes, first bytes={head!r}")
    print(f"[download] page title: {title.group(1).strip()[:120] if title else '(none)'}")
    print(f"[download] page text: {visible or '(empty)'}")
    raise RuntimeError("OneDrive did not return an Excel file - see the [download] lines above")


def count_date_cols(ws, row):
    n = 0
    for c in range(FIRST_DATE_COL, min(ws.max_column, FIRST_DATE_COL + 80) + 1):
        if cell_to_iso_date(ws.cell(row=row, column=c).value):
            n += 1
    return n


def find_block(ws, keyword, exclude, fallback):
    """Return (date_row, {channel_label: row}) for the block whose column-A title
    contains `keyword` (and not `exclude`). The first channel row below the title
    anchors the block; the date row is the row above it (searching up to the title)
    that has the most date cells. Falls back to fixed rows."""
    title_row = date_row = first = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if not (isinstance(v, str) and keyword in v and exclude not in v and v.strip() not in CHANNEL_MAP):
            continue
        for rr in range(r + 1, min(r + 8, ws.max_row + 1)):
            lab = ws.cell(row=rr, column=1).value
            if isinstance(lab, str) and lab.strip() in CHANNEL_MAP:
                cands = [(count_date_cols(ws, x), x) for x in range(rr - 1, r - 1, -1)]
                best = max(cands) if cands else (0, None)
                if best[0] >= 1:
                    title_row, date_row, first = r, best[1], rr
                break
        if date_row:
            break
    if date_row is None:
        date_row, first, last = fallback
        src = "fallback rows"
    else:
        last = first + 13
        src = f"title row {title_row}"
    rows = {}
    for r in range(first, last + 1):
        label = ws.cell(row=r, column=1).value
        if isinstance(label, str) and label.strip() in ("合计", "总计"):
            break
        if isinstance(label, str) and label.strip() in CHANNEL_MAP:
            rows[label.strip()] = r
    print(f"[blocks] '{keyword}' via {src}: date row {date_row} ({count_date_cols(ws, date_row)} date columns), "
          f"{len(rows)} channel rows ({min(rows.values()) if rows else '-'}-{max(rows.values()) if rows else '-'})")
    return date_row, rows


def scan_date_cols(ws, date_row):
    """Date columns on `date_row`; text summary columns ("9月汇总") are skipped,
    not treated as the end of the data."""
    date_cols = []
    c = FIRST_DATE_COL
    empty_run = 0
    max_col = ws.max_column
    while c <= max_col and empty_run <= 10:
        v = ws.cell(row=date_row, column=c).value
        iso = cell_to_iso_date(v)
        if iso is not None:
            date_cols.append((c, iso))
            empty_run = 0
        elif v is None:
            empty_run += 1
        c += 1
    return date_cols


def num(v):
    if isinstance(v, bool):
        return 0
    if isinstance(v, (int, float)):
        return v
    return 0


def diagnose(ws, name, date_row, rows):
    """Safe-to-log diagnostics (types / counts only, never amounts)."""
    def kind(v):
        if v is None:
            return "empty"
        if cell_to_iso_date(v):
            return "date"
        if isinstance(v, (int, float)):
            return "number"
        if isinstance(v, str):
            return "formula-text" if v.startswith("=") else "text"
        return type(v).__name__
    head = [kind(ws.cell(row=date_row, column=c).value) for c in range(1, 8)]
    print(f"[diagnose] {name}: date row cell types (A..G) = {head}")
    if rows:
        r0 = min(rows.values())
        print(f"[diagnose] {name}: first channel row {r0} cell types (A..G) = "
              f"{[kind(ws.cell(row=r0, column=c).value) for c in range(1, 8)]}")
        filled = sum(1 for r in rows.values() for c in range(2, ws.max_column + 1)
                     if isinstance(ws.cell(row=r, column=c).value, (int, float)))
        print(f"[diagnose] {name}: numeric cells in channel rows = {filled}")


def parse_records(xlsx_path):
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb[SHEET_NAME]

    by_date = {}
    for name, (kw, excl, fb, prefix) in BLOCKS.items():
        date_row, row_for_channel = find_block(ws, kw, excl, fb)
        diagnose(ws, name, date_row, row_for_channel)
        for col, iso in scan_date_cols(ws, date_row):
            rec = by_date.setdefault(iso, {"date": iso})
            for label, key in CHANNEL_MAP.items():
                row = row_for_channel.get(label)
                val = num(ws.cell(row=row, column=col).value) if row else 0
                rec[prefix + key] = val

    records = []
    for iso in sorted(by_date):
        rec = by_date[iso]
        # make sure every field exists, even for dates a block doesn't cover
        for prefix in ("", "rf_", "ns_"):
            for key in CHANNEL_MAP.values():
                rec.setdefault(prefix + key, 0)
        if any(v for k, v in rec.items() if k != "date"):
            records.append(rec)

    tot = {n: sum(r.get(p + k, 0) for r in records for k in CHANNEL_MAP.values())
           for n, (_, _, _, p) in BLOCKS.items()}
    print(f"[totals] GMV={tot['gmv']:,.0f}  refunds={tot['refund']:,.0f}  net sales={tot['net']:,.0f}")
    return records


def inject(template_path, out_path, records):
    with open(template_path, "r", encoding="utf-8") as f:
        html = f.read()

    marker = (
        'var BUILD_META = {"generatedAt":"__PENDING__","sourceNote":"__PENDING__"};\n'
        '  var REAL_RECORDS = [];'
    )
    if marker not in html:
        raise RuntimeError("template marker not found -- did the template change?")

    # GitHub Actions runs in UTC -- stamp the page in Beijing time (UTC+8).
    bj = dt.timezone(dt.timedelta(hours=8))
    generated_at = dt.datetime.now(bj).strftime("%Y-%m-%d %H:%M") + " (Beijing time)"
    meta = {
        "generatedAt": generated_at,
        "sourceNote": "运营渠道数据填报表 · 每日填报 · GMV / 退款 / 净销售(测试版)",
    }
    replacement = (
        "var BUILD_META = " + json.dumps(meta, ensure_ascii=False) + ";\n"
        "  var REAL_RECORDS = " + json.dumps(records, ensure_ascii=False) + ";"
    )
    html = html.replace(marker, replacement)

    # The template is an Artifact-style fragment (no doctype/html/head/body).
    # GitHub Pages needs a real standalone document, so wrap it here.
    full_doc = (
        "<!doctype html>\n<html lang=\"zh-CN\"><head>\n"
        "<meta charset=\"utf-8\">\n"
        "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n"
        "<meta name=\"robots\" content=\"noindex, nofollow\">\n"
        "</head><body>\n" + html + "\n</body></html>\n"
    )

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(full_doc)


def main():
    if len(sys.argv) != 3:
        print("usage: build_dashboard.py <template.html> <out.html>", file=sys.stderr)
        sys.exit(1)
    template_path, out_path = sys.argv[1], sys.argv[2]

    xlsx_tmp = "/tmp/_le_ops_fetch.xlsx"
    download_workbook(xlsx_tmp)
    records = parse_records(xlsx_tmp)
    inject(template_path, out_path, records)
    print(f"wrote {out_path} with {len(records)} day-records")


if __name__ == "__main__":
    main()
