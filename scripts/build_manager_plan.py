#!/usr/bin/env python3
"""Build the manager day-plan sheet for a given date.

Usage: python3 build_manager_plan.py YYYY-MM-DD [outfile]

Reads:
  plan-sheet.xlsx             reps' day-by-day plan (one sheet per rep)
  manager-sheet-template.xlsx filled manager sheet to copy layout from

The template's stylesheet is unreadable by openpyxl (font family > 14),
so the output is produced by editing xl/worksheets/sheet1.xml directly
inside a copy of the template xlsx. Everything else is preserved byte-for-byte.

Manager sheet layout (single sheet):
  Row 3 headers: A date, B day, C Rep Name, D time(AM), E AM pharmacy,
                 F Am (accounts), G Time(PM), H PM pharmacy, I PM (area)
  Rows 4-9: Hamdy, Mounir, Tawfeek, Adel, Hesham, Ahmed
  Row 10: Objective (A date, B day, C 'Objective', D-I cleared)

Plan sheet per rep: A date, B day, C name, D S.Time(AM), E S.Point(AM pharmacy),
  F Am Accounts, G S.Time(PM), H S.point(PM pharmacy), I Area.
  Mounir's G/H are swapped in the plan (G holds the pharmacy name, H the time);
  per the user's instruction (Nov 30, 2026) they are corrected like the others.

Objective row = Mahmoud's own row (his instruction, Dec 6, 2026).
STANDING RULES from Dec 6, 2026 (hold every night, no need to restate):
  1. Any rep name written on the Objective row goes in ENGLISH
     (Mounir, Hamdy, Adel, Hesham, Tawfeek, Ahmed), never Arabic.
  2. Delivery: the user receives the SCREENSHOT only. The xlsx is still
     produced and kept for the parent, never sent to the user.
Still open: whether the Objective row carries anything on a normal day when he
hasn't given an objective (it stays cleared until he says otherwise).
Office Meeting across the AM column was specific to Sunday Dec 6.
"""
import datetime
import os
import re
import shutil
import sys
import zipfile

import openpyxl

BASE = os.path.dirname(os.path.abspath(__file__))
PLAN = BASE + "/plan-sheet.xlsx"
TEMPLATE = BASE + "/manager-sheet-template.xlsx"

ROW_FOR_REP = [("hamdy", 4), ("mounir", 5), ("Tawfeek", 6),
               ("adel", 7), ("Hesham", 8), ("Ahmed", 9)]
REP_DISPLAY = {"hamdy": "Hamdy", "mounir": "Mounir", "Tawfeek": "Tawfeek",
               "adel": "Adel", "Hesham": "Hesham", "Ahmed": "Ahmed"}


def norm_time(v):
    """Time columns: turn numeric-looking text ('10,5', '10.5', '11') into a real
    number so it right-aligns like the other cells (user's instruction, Dec 6, 2026
    for Hesham's '10,5'). Anything else is returned untouched."""
    if isinstance(v, str):
        t = v.strip().replace(",", ".")
        try:
            f = float(t)
        except ValueError:
            return v
        return int(f) if f == int(f) else f
    return v


def excel_serial(d):
    return (d - datetime.date(1899, 12, 30)).days


def esc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


def cell_xml(ref, style, value):
    """Build a <c> element keeping the style index, value as number or inline string."""
    s_attr = f' s="{style}"' if style is not None else ""
    if value is None or (isinstance(value, str) and value.strip() == ""):
        return f'<c r="{ref}"{s_attr}/>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{s_attr}><v>{value}</v></c>'
    return (f'<c r="{ref}"{s_attr} t="inlineStr">'
            f'<is><t xml:space="preserve">{esc(value)}</t></is></c>')


def main():
    target = datetime.date.fromisoformat(sys.argv[1])
    outfile = sys.argv[2] if len(sys.argv) > 2 else (
        BASE + f"/manager-plan-{target.strftime('%d-%b').lower()}.xlsx")
    serial = excel_serial(target)
    day_name = target.strftime("%A")

    wb = openpyxl.load_workbook(PLAN, data_only=True)
    rows = {}   # row number -> dict of column letter -> value
    notes = []
    for sheet_name, rownum in ROW_FOR_REP:
        ws = wb[sheet_name]
        hit = None
        for r in range(3, ws.max_row + 1):
            v = ws.cell(r, 1).value
            if isinstance(v, datetime.datetime) and v.date() == target:
                hit = r
                break
        disp = REP_DISPLAY[sheet_name]
        if hit is None:
            notes.append(f"MISSING: no {target} row in plan sheet '{sheet_name}' ({disp})")
            rows[rownum] = {}
            continue
        g = ws.cell(hit, 7).value
        h = ws.cell(hit, 8).value
        swapped = False
        if sheet_name == "mounir" and isinstance(g, str) and isinstance(h, (int, float)):
            g, h = h, g
            swapped = True
        vals = {"D": norm_time(ws.cell(hit, 4).value),
                "E": ws.cell(hit, 5).value,
                "F": ws.cell(hit, 6).value, "G": norm_time(g), "H": h,
                "I": ws.cell(hit, 9).value}
        rows[rownum] = vals
        blanks = [k for k in "DEFGHI" if vals[k] is None or
                  (isinstance(vals[k], str) and vals[k].strip() == "")]
        if blanks:
            notes.append(f"BLANK: {disp} has empty plan cells: {', '.join(blanks)}")
        if swapped:
            notes.append(f"SWAP FIXED: {disp} PM time/pharmacy reordered "
                         f"(plan had name in time column)")
        notes.append(f"{disp}: " + " | ".join(f"{k}={vals[k]!r}" for k in "DEFGHI"))

    shutil.copy(TEMPLATE, outfile)
    with zipfile.ZipFile(TEMPLATE) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode("utf-8")

    # capture existing style indices for every cell we rewrite
    styles = {}
    for m in re.finditer(r'<c r="([A-Z]+\d+)"(?:[^>]*?\ss="(\d+)")?[^>]*>', sheet):
        styles[m.group(1)] = m.group(2)

    new_cells = {}
    for rownum in list(range(4, 10)) + [10]:
        new_cells[f"A{rownum}"] = serial
        new_cells[f"B{rownum}"] = day_name
    for rownum, vals in rows.items():
        for col, v in vals.items():
            new_cells[f"{col}{rownum}"] = v
    for col in "DEFGHI":          # clear Objective row values
        new_cells[f"{col}10"] = None

    for ref, value in new_cells.items():
        pat = re.compile(r'<c r="' + ref + r'"[^>]*?(?:/>|>.*?</c>)', re.S)
        rep = cell_xml(ref, styles.get(ref), value)
        sheet, n = pat.subn(rep, sheet, count=1)
        if n != 1:
            notes.append(f"ERROR: cell {ref} not found in template")

    # rewrite the zip with the patched sheet
    import os
    tmp = outfile + ".tmp"
    with zipfile.ZipFile(outfile) as zin, \
         zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = sheet.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp, outfile)

    print(f"OUTFILE={outfile}")
    print(f"DATE={target} ({day_name}) serial={serial}")
    for n in notes:
        print(n)


if __name__ == "__main__":
    main()
