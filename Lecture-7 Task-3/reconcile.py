#!/usr/bin/env python3
"""
Reconciliation Script: Hand-Counted Ledger vs Digital Payments
=============================================================
Reads both Excel files, maps abbreviated names via RulesBook,
reconciles entries, and generates a report in Excel and HTML.

Usage:
    python reconcile.py <file1.xlsx> <file2.xlsx> [--rules RulesBook.docx] [--output-excel report.xlsx] [--output-html report.html]
"""

import os
import re
import argparse
from datetime import datetime
from collections import Counter

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import docx

# ── Config (overridable via CLI) ─────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LEDGER_FILE = os.path.join(BASE_DIR, "01_Hand_Counted_Ledger.xlsx")
DIGITAL_FILE = os.path.join(BASE_DIR, "02_Messy_Digital_Payments.xlsx")
RULES_FILE = os.path.join(BASE_DIR, "RulesBook.docx")
OUTPUT_EXCEL = os.path.join(BASE_DIR, "Reconciliation_Report.xlsx")
OUTPUT_HTML = os.path.join(BASE_DIR, "Reconciliation_Report.html")
AMOUNT_PER_PERSON = 500  # fallback; also parsed from ledger header

# ── Helpers ─────────────────────────────────────────────────────────

def load_name_mapping(rules_path):
    """Read the Name Abbreviation table from RulesBook.docx."""
    doc = docx.Document(rules_path)
    mapping = {}
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells]
            if len(cells) >= 2 and cells[0] and cells[1]:
                if cells[0].lower() != "short form":
                    mapping[cells[0]] = cells[1]
    return mapping


def normalise_initials(name):
    """Normalise initials like 'F . K' → 'F. K' and strip whitespace."""
    if not name:
        return ""
    return re.sub(r'\s*\.\s*', '. ', name).strip().rstrip('.')


def parse_header_info(ws):
    """Parse expected total and amount per person from the ledger header."""
    amt_per = AMOUNT_PER_PERSON
    count_expected = None
    total = 0
    rows = list(ws.iter_rows(min_row=1, max_row=3, values_only=True))
    for row in rows:
        text = " ".join(str(c) for c in row if c)
        if not text:
            continue
        # Extract "Amount per person: PKR 500"
        m2 = re.search(r'Amount per person:\s*PKR\s*([\d,]+)', text, re.IGNORECASE)
        if m2:
            amt_per = int(m2.group(1).replace(",", ""))
        # Extract "Total expected: PKR 9,000"
        m = re.search(r'Total expected:\s*PKR\s*([\d,]+)', text, re.IGNORECASE)
        if m:
            total = int(m.group(1).replace(",", ""))
    if total and amt_per:
        count_expected = total // amt_per
    return amt_per, count_expected, total


def load_ledger(path):
    """Return (entries, expected_count, expected_total) from the hand-counted ledger."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    amount_per, exp_count, exp_total = parse_header_info(ws)

    rows = list(ws.iter_rows(min_row=1, values_only=True))
    entries = []
    header_seen = False
    for row in rows:
        # Detect header row
        if row[0] and str(row[0]).strip().lower() in ("sl no", "sl no", "s.no"):
            header_seen = True
            continue
        if not header_seen:
            continue
        sl = row[0]
        if sl is None or str(sl).strip().upper() in ("TOTAL", "TOTAL", ""):
            continue
        try:
            sl_no = int(sl)
        except (ValueError, TypeError):
            continue
        name = str(row[1]).strip() if row[1] else ""
        amount = row[2]
        date_val = row[3]
        entries.append({
            "sl_no": sl_no,
            "name": name,
            "amount": float(amount) if amount else 0,
            "date": str(date_val) if date_val else "",
            "source": "Ledger",
        })
    wb.close()
    return entries, exp_count, exp_total


def load_digital(path, name_mapping):
    """Return list of dicts from the digital payments export."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(min_row=1, values_only=True))

    entries = []
    header_seen = False
    reverse_map = {v: k for k, v in name_mapping.items()}  # full → short

    for row in rows:
        if row[0] and str(row[0]).strip().lower() in ("transaction id", "transaction id"):
            header_seen = True
            continue
        if not header_seen:
            continue
        txn = row[0]
        if txn is None or str(txn).strip().upper() in ("TOTAL", "TOTAL", ""):
            continue
        txn_id = str(txn).strip()
        date_val = str(row[1]).strip() if row[1] else ""
        amount = row[2]
        sender_raw = str(row[3]).strip() if row[3] else ""

        # Map initials to full name
        normalised = normalise_initials(sender_raw)
        mapped_name = name_mapping.get(normalised, "")
        if not mapped_name and sender_raw:
            mapped_name = sender_raw  # keep original if unmappable

        entries.append({
            "txn_id": txn_id,
            "date": date_val,
            "amount": float(amount) if amount else 0,
            "sender_raw": sender_raw,
            "sender_mapped": mapped_name,
            "source": "Digital",
        })
    wb.close()
    return entries


# ── Reconciliation Logic ────────────────────────────────────────────

def reconcile(ledger, digital, count_expected, total_expected):
    """
    Cross-reference ledger vs digital payments.
    Tracks 1-to-many: if one ledger person has 2+ digital txns, those extra are flagged.
    Returns dict with: matched, ledger_only, extra_digital, digital_unnamed, summary.
    """
    ledger_map = {e["name"]: e for e in ledger}

    # Group digital by mapped name
    digital_by_name = {}
    for e in digital:
        n = e["sender_mapped"]
        if n:
            digital_by_name.setdefault(n, []).append(e)

    ledger_names = set(ledger_map.keys())
    digital_names = set(digital_by_name.keys())

    matched_names = ledger_names & digital_names
    ledger_only_names = ledger_names - digital_names
    digital_only_names = digital_names - ledger_names

    matched = []
    extra_digital = []  # 2nd+ digital txn for a person already matched once

    for name in sorted(matched_names):
        l = ledger_map[name]
        d_txns = digital_by_name[name]
        # First txn = matched pair
        matched.append({
            "name": name,
            "ledger_amount": l["amount"],
            "digital_amount": d_txns[0]["amount"],
            "ledger_date": l["date"],
            "digital_date": d_txns[0]["date"],
            "txn_id": d_txns[0]["txn_id"],
            "match": "OK" if l["amount"] == d_txns[0]["amount"] else "AMOUNT MISMATCH",
        })
        # Remaining txns = extra (duplicate/double payment)
        for d in d_txns[1:]:
            extra_digital.append({
                "name": name,
                "txn_id": d["txn_id"],
                "date": d["date"],
                "amount": d["amount"],
            })

    ledger_only = [ledger_map[n] for n in ledger_only_names]
    digital_unnamed = [e for e in digital if not e["sender_mapped"]]
    digital_only_named = []
    for n in digital_only_names:
        for d in digital_by_name[n]:
            digital_only_named.append(d)

    # Track amounts
    total_ledger = round(sum(e["amount"] for e in ledger), 2)
    total_digital = round(sum(e["amount"] for e in digital), 2)
    ledger_matched_amt = round(sum(m["ledger_amount"] for m in matched), 2)
    ledger_only_amt = round(sum(e["amount"] for e in ledger_only), 2)
    digital_unnamed_amt = round(sum(e["amount"] for e in digital_unnamed), 2)
    digital_only_named_amt = round(sum(e["amount"] for e in digital_only_named), 2)
    extra_digital_amt = round(sum(e["amount"] for e in extra_digital), 2)

    count_ledger = len(ledger)
    count_digital = len(digital)
    count_matched = len(matched)
    count_extra = len(extra_digital)

    amount_per_person = round(total_expected / count_expected) if count_expected else 500
    summary = {
        "expected_total": total_expected,
        "expected_count": count_expected,
        "amount_per_person": amount_per_person,
        "ledger_total": total_ledger,
        "ledger_count": count_ledger,
        "digital_total": total_digital,
        "digital_count": count_digital,
        "matched_count": count_matched,
        "matched_amount": ledger_matched_amt,
        "ledger_only_count": len(ledger_only),
        "ledger_only_amount": ledger_only_amt,
        "digital_unnamed_count": len(digital_unnamed),
        "digital_unnamed_amount": digital_unnamed_amt,
        "digital_only_named_count": len(digital_only_named),
        "extra_digital_count": count_extra,
        "extra_digital_amount": extra_digital_amt,
        "still_missing_count": count_expected - len(
            ledger_names | digital_names
        ),
    }
    accounted = total_ledger + digital_unnamed_amt + digital_only_named_amt + extra_digital_amt
    summary["still_missing_amount"] = round(max(0, total_expected - accounted), 2)
    summary["ledger_shortfall"] = round(max(0, total_expected - total_ledger), 2)
    summary["digital_shortfall"] = round(max(0, total_expected - total_digital), 2)

    return {
        "matched": matched,
        "ledger_only": ledger_only,
        "digital_only_named": digital_only_named,
        "digital_unnamed": digital_unnamed,
        "extra_digital": extra_digital,
        "summary": summary,
    }


# ── Styling ─────────────────────────────────────────────────────────

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
OK_FILL = PatternFill("solid", fgColor="C6EFCE")
WARN_FILL = PatternFill("solid", fgColor="FFC7CE")
MISSING_FILL = PatternFill("solid", fgColor="FFEB9C")
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)

def style_header(ws, row, max_col):
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

def auto_width(ws, max_col, max_row):
    for col in range(1, max_col + 1):
        lengths = []
        for row in range(1, max_row + 1):
            v = ws.cell(row=row, column=col).value
            if v is not None:
                lengths.append(len(str(v)))
        best = max(lengths) + 3 if lengths else 10
        ws.column_dimensions[get_column_letter(col)].width = min(best, 40)


# ── Excel Report ────────────────────────────────────────────────────

def write_excel(result, path):
    wb = openpyxl.Workbook()

    # ── Sheet 1: Summary ──
    ws = wb.active
    ws.title = "Summary"
    s = result["summary"]

    ws["A1"] = "RECONCILIATION REPORT"
    ws["A2"] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws.merge_cells("A1:F1")
    ws.merge_cells("A2:F2")

    headers = ["Metric", "Value"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, 2)

    data = [
        ("Amount Per Person", f"PKR {s['amount_per_person']:,}"),
        (f"Total Expected ({s['expected_count']} persons)", f"PKR {s['expected_total']:,}"),
        ("", ""),
        ("LEDGER (Hand-Counted)", ""),
        ("  Entries Recorded", s["ledger_count"]),
        ("  Total Amount", f"PKR {s['ledger_total']:,}"),
        ("  Shortfall vs Expected", f"PKR {s['ledger_shortfall']:,}"),
        ("", ""),
        ("DIGITAL PAYMENTS", ""),
        ("  Transactions", s["digital_count"]),
        ("  Total Amount", f"PKR {s['digital_total']:,}"),
        ("  Shortfall vs Expected", f"PKR {s['digital_shortfall']:,}"),
        ("", ""),
        ("RECONCILIATION", ""),
        ("  Matched Entries", s["matched_count"]),
        ("  Matched Amount", f"PKR {s['matched_amount']:,}"),
        ("  In Ledger but NOT in Digital", s["ledger_only_count"]),
        ("  In Digital but NOT in Ledger (unmapped)", s["digital_unnamed_count"]),
        ("  Extra Digital (double payments)", f"{s['extra_digital_count']} (PKR {s['extra_digital_amount']:,})"),
        ("  Still Missing (not in either)", s["still_missing_count"]),
        ("  Missing Amount (unaccounted)", f"PKR {s['still_missing_amount']:,}"),
    ]
    for r, (label, val) in enumerate(data, 5):
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=2, value=val)

    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 22

    # ── Sheet 2: Matched ──
    ws2 = wb.create_sheet("Matched Entries")
    headers = ["#", "Name", "Ledger Amount", "Digital Amount", "Ledger Date", "Digital Date", "Txn ID", "Status"]
    for i, h in enumerate(headers, 1):
        ws2.cell(row=1, column=i, value=h)
    style_header(ws2, 1, len(headers))

    for idx, m in enumerate(result["matched"], 1):
        r = idx + 1
        ws2.cell(row=r, column=1, value=idx)
        ws2.cell(row=r, column=2, value=m["name"])
        ws2.cell(row=r, column=3, value=m["ledger_amount"])
        ws2.cell(row=r, column=4, value=m["digital_amount"])
        ws2.cell(row=r, column=5, value=m["ledger_date"])
        ws2.cell(row=r, column=6, value=m["digital_date"])
        ws2.cell(row=r, column=7, value=m["txn_id"])
        ws2.cell(row=r, column=8, value=m["match"])
        fill = OK_FILL if m["match"] == "OK" else WARN_FILL
        for c in range(1, len(headers) + 1):
            ws2.cell(row=r, column=c).fill = fill
            ws2.cell(row=r, column=c).border = THIN_BORDER
    auto_width(ws2, len(headers), len(result["matched"]) + 1)

    # ── Sheet 3: Missing from Digital ──
    ws3 = wb.create_sheet("Missing from Digital")
    headers = ["#", "Name", "Amount", "Date in Ledger"]
    for i, h in enumerate(headers, 1):
        ws3.cell(row=1, column=i, value=h)
    style_header(ws3, 1, len(headers))

    for idx, e in enumerate(result["ledger_only"], 1):
        r = idx + 1
        ws3.cell(row=r, column=1, value=idx)
        ws3.cell(row=r, column=2, value=e["name"])
        ws3.cell(row=r, column=3, value=e["amount"])
        ws3.cell(row=r, column=4, value=e["date"])
        for c in range(1, len(headers) + 1):
            ws3.cell(row=r, column=c).fill = WARN_FILL
            ws3.cell(row=r, column=c).border = THIN_BORDER
    auto_width(ws3, len(headers), len(result["ledger_only"]) + 1)

    # ── Sheet 4: Unnamed in Digital ──
    ws4 = wb.create_sheet("Unnamed Digital Txns")
    headers = ["#", "Txn ID", "Date", "Amount"]
    for i, h in enumerate(headers, 1):
        ws4.cell(row=1, column=i, value=h)
    style_header(ws4, 1, len(headers))

    for idx, e in enumerate(result["digital_unnamed"], 1):
        r = idx + 1
        ws4.cell(row=r, column=1, value=idx)
        ws4.cell(row=r, column=2, value=e["txn_id"])
        ws4.cell(row=r, column=3, value=e["date"])
        ws4.cell(row=r, column=4, value=e["amount"])
        for c in range(1, len(headers) + 1):
            ws4.cell(row=r, column=c).fill = MISSING_FILL
            ws4.cell(row=r, column=c).border = THIN_BORDER
    auto_width(ws4, len(headers), len(result["digital_unnamed"]) + 1)

    # ── Sheet 5: Extra Digital (double payments / duplicates) ──
    ws5 = wb.create_sheet("Extra Digital Txns")
    headers = ["#", "Name", "Txn ID", "Date", "Amount"]
    for i, h in enumerate(headers, 1):
        ws5.cell(row=1, column=i, value=h)
    style_header(ws5, 1, len(headers))
    for idx, e in enumerate(result.get("extra_digital", []), 1):
        r = idx + 1
        ws5.cell(row=r, column=1, value=idx)
        ws5.cell(row=r, column=2, value=e["name"])
        ws5.cell(row=r, column=3, value=e["txn_id"])
        ws5.cell(row=r, column=4, value=e["date"])
        ws5.cell(row=r, column=5, value=e["amount"])
        for c in range(1, len(headers) + 1):
            ws5.cell(row=r, column=c).fill = MISSING_FILL
            ws5.cell(row=r, column=c).border = THIN_BORDER
    auto_width(ws5, len(headers), len(result.get("extra_digital", [])) + 1)

    # ── Sheet 6: Full Cross-Reference ──
    ws6 = wb.create_sheet("Full Cross-Reference")
    headers = ["Name", "In Ledger?", "In Digital?", "Ledger Amount", "Digital Amount", "Ledger Date", "Digital Txn ID", "Status"]
    for i, h in enumerate(headers, 1):
        ws6.cell(row=1, column=i, value=h)
    style_header(ws6, 1, len(headers))

    ledger_map = {e["name"]: e for e in ledger}
    # Build cross-reference: every digital txn gets its own row (including extras)
    rows_data = []
    seen_names_from_digital = set()

    for d in digital:
        name = d["sender_mapped"] if d["sender_mapped"] else d["txn_id"] + " (unnamed)"
        l = ledger_map.get(d["sender_mapped"]) if d["sender_mapped"] else None
        in_l = "Yes" if l else "No"
        in_d = "Yes"
        l_amt = l["amount"] if l else "-"
        d_amt = d["amount"]
        l_date = l["date"] if l else "-"
        d_txn = d["txn_id"]
        if l and l["amount"] == d["amount"]:
            # Mark as extra if another txn for same person already placed first
            if d["sender_mapped"] in seen_names_from_digital:
                status = "EXTRA DIGITAL"
            else:
                status = "MATCHED"
                seen_names_from_digital.add(d["sender_mapped"])
        elif l:
            status = "AMOUNT MISMATCH"
        else:
            status = "ONLY IN DIGITAL (unnamed)" if not d["sender_mapped"] else "ONLY IN DIGITAL"
        rows_data.append((name, in_l, in_d, l_amt, d_amt, l_date, d_txn, status))

    # Add ledger-only persons (no digital txn at all)
    for e in ledger:
        if e["name"] not in {d["sender_mapped"] for d in digital if d["sender_mapped"]}:
            rows_data.append((e["name"], "Yes", "No", e["amount"], "-", e["date"], "-", "MISSING FROM DIGITAL"))

    rows_data.sort(key=lambda r: r[0].lower())

    for idx, row_data in enumerate(rows_data, 2):
        for c, val in enumerate(row_data, 1):
            ws6.cell(row=idx, column=c, value=val)
            ws6.cell(row=idx, column=c).border = THIN_BORDER
            if "MISSING" in str(val):
                ws6.cell(row=idx, column=c).fill = WARN_FILL
            elif val == "MATCHED":
                ws6.cell(row=idx, column=c).fill = OK_FILL
            elif "EXTRA" in str(val):
                ws6.cell(row=idx, column=c).fill = MISSING_FILL

    auto_width(ws6, len(headers), len(rows_data) + 1)

    wb.save(path)
    print(f"✓ Excel report saved → {path}")


# ── HTML Report ─────────────────────────────────────────────────────

def write_html(result, path):
    s = result["summary"]

    def sheet1_html():
        rows = f"""
        <tr><td>Amount Per Person</td><td>PKR {s['amount_per_person']:,}</td></tr>
        <tr><td>Total Expected ({s['expected_count']} persons)</td><td>PKR {s['expected_total']:,}</td></tr>
        <tr class="section"><td colspan="2"><strong>LEDGER (Hand-Counted)</strong></td></tr>
        <tr><td>&nbsp;&nbsp;Entries Recorded</td><td>{s['ledger_count']}</td></tr>
        <tr><td>&nbsp;&nbsp;Total Amount</td><td>PKR {s['ledger_total']:,}</td></tr>
        <tr><td>&nbsp;&nbsp;Shortfall vs Expected</td><td class="{'warn' if s['ledger_shortfall'] > 0 else 'ok'}">PKR {s['ledger_shortfall']:,}</td></tr>
        <tr class="section"><td colspan="2"><strong>DIGITAL PAYMENTS</strong></td></tr>
        <tr><td>&nbsp;&nbsp;Transactions</td><td>{s['digital_count']}</td></tr>
        <tr><td>&nbsp;&nbsp;Total Amount</td><td>PKR {s['digital_total']:,}</td></tr>
        <tr><td>&nbsp;&nbsp;Shortfall vs Expected</td><td class="{'warn' if s['digital_shortfall'] > 0 else 'ok'}">PKR {s['digital_shortfall']:,}</td></tr>
        <tr class="section"><td colspan="2"><strong>RECONCILIATION</strong></td></tr>
        <tr><td>&nbsp;&nbsp;Matched Entries</td><td>{s['matched_count']}</td></tr>
        <tr><td>&nbsp;&nbsp;Matched Amount</td><td>PKR {s['matched_amount']:,}</td></tr>
        <tr><td>&nbsp;&nbsp;In Ledger but NOT in Digital</td><td class="warn">{s['ledger_only_count']}</td></tr>
        <tr><td>&nbsp;&nbsp;In Digital but Unmapped</td><td class="warn">{s['digital_unnamed_count']}</td></tr>
        <tr><td>&nbsp;&nbsp;Extra Digital (double payments)</td><td class="warn">{s['extra_digital_count']} (PKR {s['extra_digital_amount']:,})</td></tr>
        <tr><td>&nbsp;&nbsp;Still Missing (not recorded anywhere)</td><td class="warn">{s['still_missing_count']}</td></tr>
        <tr><td>&nbsp;&nbsp;Unaccounted Amount</td><td class="warn">PKR {s['still_missing_amount']:,}</td></tr>
        """
        return rows

    def table_rows(items, cols, col_keys):
        rows = []
        for idx, item in enumerate(items, 1):
            rows.append("<tr>")
            rows.append(f"<td>{idx}</td>")
            for k in col_keys:
                v = item.get(k, "")
                rows.append(f"<td>{v}</td>")
            rows.append("</tr>")
        return "\n".join(rows)

    matched_rows = table_rows(result["matched"],
        ["#", "Name", "Ledger Amount", "Digital Amount", "Ledger Date", "Digital Date", "Status"],
        ["name", "ledger_amount", "digital_amount", "ledger_date", "digital_date", "match"])

    ledger_only_rows = table_rows(result["ledger_only"],
        ["#", "Name", "Amount", "Date"],
        ["name", "amount", "date"])

    unnamed_rows = table_rows(result["digital_unnamed"],
        ["#", "Txn ID", "Date", "Amount"],
        ["txn_id", "date", "amount"])

    extra_rows = table_rows(result.get("extra_digital", []),
        ["#", "Name", "Txn ID", "Date", "Amount"],
        ["name", "txn_id", "date", "amount"])

    # Cross-reference table — each digital txn gets its own row, then ledger-only added
    ledger_map = {e["name"]: e for e in ledger}
    seen_names = set()
    xref_rows = []

    for d in digital:
        name = d["sender_mapped"] if d["sender_mapped"] else d["txn_id"]
        l = ledger_map.get(d["sender_mapped"]) if d["sender_mapped"] else None
        in_l = "Yes" if l else "No"
        in_d = "Yes"
        l_amt = f"PKR {l['amount']:,.0f}" if l else "-"
        d_amt = f"PKR {d['amount']:,.0f}"
        l_date = l["date"] if l else "-"
        d_txn = d["txn_id"]
        label = name if d["sender_mapped"] else f"{d['txn_id']} (unnamed)"
        if l and l["amount"] == d["amount"]:
            if d["sender_mapped"] in seen_names:
                status = "⚠️ Extra Digital"
            else:
                status = "✅ Matched"
                seen_names.add(d["sender_mapped"])
        elif l:
            status = "⚠️ Amount Mismatch"
        else:
            status = "❓ Unnamed txn" if not d["sender_mapped"] else "❓ Only in Digital"
        cls = " class='warn-row'" if "Extra" in status else ""
        xref_rows.append(f"<tr{cls}><td>{label}</td><td>{in_l}</td><td>{in_d}</td><td>{l_amt}</td><td>{d_amt}</td><td>{l_date}</td><td>{d_txn}</td><td>{status}</td></tr>")

    # Ledger-only persons
    for e in ledger:
        if e["name"] not in {d["sender_mapped"] for d in digital if d["sender_mapped"]}:
            xref_rows.append(f"<tr><td>{e['name']}</td><td>Yes</td><td>No</td><td>PKR {e['amount']:,.0f}</td><td>-</td><td>{e['date']}</td><td>-</td><td>❌ Missing from Digital</td></tr>")

    # Sort by name
    xref_rows.sort(key=lambda r: r.split(">")[1].split("<")[0].lower() if ">" in r else "")
    xref_html = "\n".join(xref_rows)

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Reconciliation Report</title>
<style>
  * {{ margin: 0; padding: 0; box-sizing: border-box; }}
  body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
          background: #f5f7fa; color: #1a1a2e; padding: 20px; }}
  .container {{ max-width: 1100px; margin: 0 auto; }}
  h1 {{ font-size: 1.6rem; margin-bottom: 4px; color: #1a1a2e; }}
  .subtitle {{ color: #666; margin-bottom: 20px; font-size: 0.9rem; }}
  h2 {{ font-size: 1.2rem; margin: 24px 0 10px; color: #1a1a2e;
         border-bottom: 2px solid #1F4E79; padding-bottom: 4px; }}
  table {{ width: 100%; border-collapse: collapse; margin-bottom: 20px;
           background: white; border-radius: 8px; overflow: hidden;
           box-shadow: 0 1px 4px rgba(0,0,0,0.08); }}
  th {{ background: #1F4E79; color: white; padding: 10px 12px;
        text-align: left; font-size: 0.85rem; }}
  td {{ padding: 8px 12px; border-bottom: 1px solid #e8ecf0; font-size: 0.85rem; }}
  tr:hover {{ background: #f0f4ff; }}
  .summary td:first-child {{ font-weight: 500; width: 280px; }}
  .section td {{ background: #eef3f8; font-size: 0.9rem; padding: 6px 12px; }}
  .ok {{ color: #2e7d32; font-weight: 600; }}
  .warn {{ color: #c62828; font-weight: 600; }}
  .warn-row {{ background: #fff3e0; }}
  .badge {{ display: inline-block; padding: 2px 8px; border-radius: 4px;
             font-size: 0.75rem; font-weight: 600; }}
  .badge-ok {{ background: #c8e6c9; color: #2e7d32; }}
  .badge-warn {{ background: #ffcdd2; color: #c62828; }}
  .badge-missing {{ background: #ffecb3; color: #e65100; }}
  .totals-row {{ background: #e8eaf6; font-weight: 600; }}
  @media print {{ body {{ background: white; }} table {{ box-shadow: none; }} }}
</style>
</head>
<body>
<div class="container">
<h1>RECONCILIATION REPORT</h1>
<p class="subtitle">Hand-Counted Ledger vs Digital Payments &mdash; Generated {datetime.now().strftime('%Y-%m-%d %H:%M')}</p>

<h2>SUMMARY</h2>
<table class="summary">{sheet1_html()}</table>

<h2>✅ Matched Entries ({len(result['matched'])})</h2>
<table>
  <tr><th>#</th><th>Name</th><th>Ledger Amt</th><th>Digital Amt</th><th>Ledger Date</th><th>Digital Date</th><th>Status</th></tr>
  {matched_rows}
</table>

<h2>❌ In Ledger but Missing from Digital ({len(result['ledger_only'])})</h2>
<table>
  <tr><th>#</th><th>Name</th><th>Amount</th><th>Date</th></tr>
  {ledger_only_rows}
</table>

<h2>❓ Unnamed Digital Transactions ({len(result['digital_unnamed'])})</h2>
<table>
  <tr><th>#</th><th>Txn ID</th><th>Date</th><th>Amount</th></tr>
  {unnamed_rows}
</table>

<h2>⚠️ Extra Digital Payments — Double Sent ({len(result.get('extra_digital',[]))})</h2>
<table>
  <tr><th>#</th><th>Name</th><th>Txn ID</th><th>Date</th><th>Amount</th></tr>
  {extra_rows}
</table>

<h2>FULL CROSS-REFERENCE</h2>
<table>
  <tr><th>Name</th><th>In Ledger?</th><th>In Digital?</th><th>Ledger Amt</th><th>Digital Amt</th><th>Ledger Date</th><th>Digital Txn</th><th>Status</th></tr>
  {xref_html}
</table>
<p style="text-align:center;color:#888;font-size:0.8rem;margin-top:30px">
  Generated by Reconciliation Script &mdash; {datetime.now().strftime('%Y-%m-%d %H:%M')}
</p>
</div>
</body>
</html>"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"✓ HTML report saved  → {path}")


# ── Main ────────────────────────────────────────────────────────────

def parse_args():
    """Parse command-line arguments."""
    parser = argparse.ArgumentParser(
        description="Reconcile Hand-Counted Ledger vs Digital Payments"
    )
    parser.add_argument("file1", nargs="?", default=LEDGER_FILE,
                        help="Ledger Excel file (file-1)")
    parser.add_argument("file2", nargs="?", default=DIGITAL_FILE,
                        help="Digital Payments Excel file (file-2)")
    parser.add_argument("--rules", default=RULES_FILE,
                        help="RulesBook.docx with name mappings")
    parser.add_argument("--output-excel", default=OUTPUT_EXCEL,
                        help="Output Excel report path")
    parser.add_argument("--output-html", default=OUTPUT_HTML,
                        help="Output HTML report path")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()

    print("=" * 55)
    print("  RECONCILIATION ENGINE")
    print("  Ledger vs Digital Payments")
    print("=" * 55)

    # 1. Load name mapping
    print("Loading name mapping from RulesBook...")
    name_mapping = load_name_mapping(args.rules)
    # --- Raw dump: RulesBook table ---
    print(f"\n{'─'*50}")
    print(f"RAW DATA — RulesBook: {args.rules}")
    doc = docx.Document(args.rules)
    for table in doc.tables:
        for row in table.rows:
            print([cell.text.strip() for cell in row.cells])
    print(f"{'─'*50}\n")
    # --- end dump ---
    print(f"   Found {len(name_mapping)} mappings:")
    for short, full in name_mapping.items():
        print(f"     {short:>6s} -> {full}")

    # 2. Load ledger
    print("Loading Hand-Counted Ledger...")
    global ledger
    ledger, count_expected, total_expected = load_ledger(args.file1)
    # --- Raw file dump ---
    print(f"\n{'─'*50}")
    print(f"RAW DATA — File 1 (Ledger): {args.file1}")
    wb1 = openpyxl.load_workbook(args.file1, data_only=True)
    for name in wb1.sheetnames:
        ws = wb1[name]
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
            print([str(c) if c is not None else "" for c in row])
    wb1.close()
    print(f"{'─'*50}\n")
    # --- end dump ---
    if not count_expected:
        count_expected = len(ledger)
        total_expected = len(ledger) * AMOUNT_PER_PERSON
        print(f"   (could not parse header; estimating {count_expected} persons from ledger rows)")
    print(f"   {len(ledger)} entries found (expected: {count_expected} persons, PKR {total_expected:,})")

    # 3. Load digital payments
    print("Loading Digital Payments...")
    digital = load_digital(args.file2, name_mapping)
    # --- Raw file dump ---
    print(f"\n{'─'*50}")
    print(f"RAW DATA — File 2 (Digital Payments): {args.file2}")
    wb2 = openpyxl.load_workbook(args.file2, data_only=True)
    for name in wb2.sheetnames:
        ws = wb2[name]
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
            print([str(c) if c is not None else "" for c in row])
    wb2.close()
    print(f"{'─'*50}\n")
    # --- end dump ---
    print(f"   {len(digital)} transactions found")
    for d in digital:
        src = f"-> {d['sender_mapped']}" if d['sender_mapped'] else "(unnamed)"
        print(f"     {d['txn_id']:>8s}  {d['amount']:>5.0f}  {d['sender_raw']:<10s} {src}")

    # 4. Reconcile
    print("Reconciling...")
    result = reconcile(ledger, digital, count_expected, total_expected)

    # 5. Print summary
    s = result["summary"]
    print()
    print("-" * 55)
    print(f"  Expected ({s['expected_count']} x {s['amount_per_person']})".ljust(38), f"PKR {s['expected_total']:,}")
    print(f"  Ledger Total ({s['ledger_count']} entries)".ljust(38), f"PKR {s['ledger_total']:,}")
    print(f"  Digital Total ({s['digital_count']} txns)".ljust(38), f"PKR {s['digital_total']:,}")
    print("-" * 55)
    print(f"  [OK] Matched".ljust(38), f"{s['matched_count']}  (PKR {s['matched_amount']:,})")
    print(f"  [X] In Ledger only".ljust(38), f"{s['ledger_only_count']}  (PKR {s['ledger_only_amount']:,})")
    print(f"  [?] Digital unnamed".ljust(38), f"{s['digital_unnamed_count']}  (PKR {s['digital_unnamed_amount']:,})")
    print(f"  [!] Extra Digital (double)".ljust(38), f"{s['extra_digital_count']}  (PKR {s['extra_digital_amount']:,})")
    print(f"  [?] Digital only (named)".ljust(38), f"{s['digital_only_named_count']}")
    print(f"  Still missing".ljust(38), f"{s['still_missing_count']}  (PKR {s['still_missing_amount']:,})")
    print("-" * 55)

    # 6. Generate reports
    print()
    write_excel(result, args.output_excel)
    write_html(result, args.output_html)

    print(f"\n{'=' * 55}")
    print(f"  Done!")
    print(f"  Excel: {args.output_excel}")
    print(f"  HTML:  {args.output_html}")
    print(f"{'=' * 55}")
