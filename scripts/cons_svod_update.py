"""Consolidation file 'Adtech_прогноз_..._для конс' from the master: '15 CONS'!A93:M152 -> 'Свод'!A2:M61 as values (master README).

The previous file is the template (formats kept). Sent months must not change: every month that was 'факт' in the previous file
is checked to be equal to the master's output (the master takes them from its archive, '15 CONS' rows 81-87).
The master's control row 67 must be 0 and '16 Проверки' must have no 'ПРОВЕРИТЬ'.
Usage: python3 -I cons_svod_update.py MASTER.xlsx PREV_FILE.xlsx OUT.xlsx
"""
import sys, openpyxl
MASTER, PREV, OUT = sys.argv[1:4]
wm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
cons = list(wm['15 CONS'].iter_rows(min_row=1, max_row=152, max_col=14, values_only=True))
assert str(cons[90][0]).startswith('Выгрузка для консолидации'), cons[90][0]
assert all(v == 0 for v in cons[66][1:14]), ('15 CONS row 67', cons[66])
chk = [r[4] for r in wm['16 Проверки'].iter_rows(min_row=6, max_row=120, max_col=5, values_only=True)]
assert not [s for s in chk if isinstance(s, str) and 'ПРОВЕР' in s], 'checks'
block = [list(r[:13]) for r in cons[92:152]]                       # A93:M152
assert block[1][0] == 'P&L, RUB' and block[58][0].strip() == 'EBITDA' and len(block) == 60
wb = openpyxl.load_workbook(PREV); ws = wb['Свод']
assert ws['A3'].value == 'P&L, RUB' and str(ws['A60'].value).strip() == 'EBITDA'
for i, row in enumerate(block):
    assert (ws.cell(2 + i, 1).value or '') == (row[0] or ''), (2 + i, ws.cell(2 + i, 1).value, row[0])
sent = [c for c in range(2, 14) if ws.cell(2, c).value == 'факт']
diff = []
for i, row in enumerate(block[2:], start=4):
    for c in sent:
        a, b = ws.cell(i, c).value, row[c - 1]
        if (a is None) != (b is None) or (a is not None and abs(a - b) > 0.5): diff.append((ws.cell(i, 1).value, ws.cell(3, c).value, a, b))
assert not diff, ('sent months changed', diff[:10])
changed = []
for i, row in enumerate(block):
    for c in range(1, 14):
        cell = ws.cell(2 + i, c); new = row[c - 1]
        if cell.value != new and not (isinstance(cell.value, (int, float)) and isinstance(new, (int, float)) and abs(cell.value - new) < 0.005):
            changed.append((2 + i, c)); cell.value = new
wb.properties.creator = None; wb.properties.lastModifiedBy = None                 # no personal names in the deliverable
wb.save(OUT)
mon = [ws.cell(3, c).value for c in range(2, 14)]
print('sent months unchanged:', [ws.cell(3, c).value for c in sent])
print('row 2 now:', [ws.cell(2, c).value for c in range(2, 14)])
print('cells changed:', len(changed), 'in columns', sorted({mon[c - 2] for _, c in changed if c > 1}))
for r in (16, 26, 30, 32, 35, 36, 37, 49, 53, 55, 60):
    print(ws.cell(r, 1).value, [round((ws.cell(r, c).value or 0) / 1e6, 2) for c in (12, 13)], 'year', round(sum(ws.cell(r, c).value or 0 for c in range(2, 14)) / 1e6, 1))
