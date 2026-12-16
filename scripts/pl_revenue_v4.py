"""Разводка PL по KPI: revenue by segment from the final master (user, 16.12: «обнови по финальной выручке из этой версии мастера»).

Revenue rows 5-12 (8 segments), every month Jan-Dec = master '13 Для слайда' rows 13-20, columns T:AE (млн, rounded to 0.01 as in
the file). November is closed in the master (B6 = 11): final revenue by the split, incl. 1С. December = the master's forecast.
Costs, Capex and all formulas are not touched. Headers: November and the 11-month column become 'Факт'.
Usage: python3 -I pl_revenue_v4.py MASTER.xlsx PL_IN.xlsx PL_OUT.xlsx   (v4 16.12; v5 16.12 - 1С ММТ marked as non-suppliers)
"""
import sys, openpyxl
MASTER, PL_IN, PL_OUT = sys.argv[1:4]
wm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
cfg = {r[0]: r[1] for r in wm['01 Config'].iter_rows(min_row=6, max_row=6, max_col=2, values_only=True)}
assert int(list(cfg.values())[0]) == 11, cfg
sd = {str(r[0]).strip(): r[19:31] for r in wm['13 Для слайда'].iter_rows(min_row=13, max_row=20, max_col=31, values_only=True)}
gross = [r for r in wm['10 PL'].iter_rows(min_row=4, max_row=60, max_col=16, values_only=True) if r[1] == 'Gross Revenue'][0][4:16]
for m in range(12):                                                   # segments add up to Gross Revenue of '10 PL'
    assert abs(sum(sd[k][m] or 0 for k in sd) - gross[m] / 1e6) < 0.01, (m, sum(sd[k][m] or 0 for k in sd), gross[m])
wb = openpyxl.load_workbook(PL_IN); ws = wb['Сегментный PL']
assert [ws.cell(3, c).value.strip() for c in range(2, 14)] == ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август',
                                                              'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']
log = []
for r in range(5, 13):
    lab = ws.cell(r, 1).value.strip(); v = sd[lab]
    for c in range(2, 14):
        new = round(v[c - 2] or 0, 2); old = ws.cell(r, c).value
        if abs((old or 0) - new) > 0.004: log.append((lab, ws.cell(3, c).value, old, new))
        ws.cell(r, c).value = new
assert ws['L2'].value in ('Предфакт', 'Факт') and ws['P2'].value in ('Факт + предфакт', 'Факт')   # also re-run on an updated file
ws['L2'] = 'Факт'; ws['P2'] = 'Факт'
wb.properties.creator = None; wb.properties.lastModifiedBy = None
wb.save(PL_OUT)
print('cells changed:', len(log))
for x in log: print('  ', x)
