"""Разводка PL по KPI: report with hard numbers only (user, 11.12) - all cell notes removed (sources / method / master
references); no external links, defined names or hyperlinks in the file (checked). In-sheet totals (SUM) kept.
Usage: python3 -I pl_strip_notes_1211.py PL_IN.xlsx PL_OUT.xlsx
"""
import sys, openpyxl
IN, OUT = sys.argv[1:3]
wb = openpyxl.load_workbook(IN)
assert not wb.defined_names and not getattr(wb, '_external_links', [])
for ws in wb.worksheets:
    assert not ws._hyperlinks
    for row in ws.iter_rows():
        for c in row:
            if c.comment: print('removed note', ws.title, c.coordinate); c.comment = None
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith('=') and ('!' in v or '[' in v): raise SystemExit(f'link in {c.coordinate}: {v}')
wb.properties.creator = None; wb.properties.lastModifiedBy = None
wb.save(OUT)
