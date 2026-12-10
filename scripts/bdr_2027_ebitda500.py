"""БДР AdTech 2027 (upload version): revenue 'Выручка от рекламных агентств' raised so that the year's
'EBITDA после Сервисных услуг' = 500 000 тыс руб exactly. The increase is spread over months in proportion to the current
monthly revenue (same seasonality); rounding remainder to December. Other rows unchanged.
Usage: python3 -I bdr_2027_ebitda500.py IN.xlsx OUT_filled.xlsx [target, тыс руб]   (then recalc and bdr_2027_upload.py)
"""
import sys, openpyxl
from decimal import Decimal, ROUND_HALF_UP
IN, OUT = sys.argv[1:3]
TARGET = Decimal(sys.argv[3]) if len(sys.argv) > 3 else Decimal('500000')
wv = openpyxl.load_workbook(IN, data_only=True)['Итого']
wb = openpyxl.load_workbook(IN); ws = wb['Итого']
row = {(ws.cell(r, 3).value or '').strip(): r for r in range(4, ws.max_row + 1)}
rv, eb = row['AC.PL.01008'], row['AC.PL.01534']
assert ws.cell(rv, 2).value.strip() == 'Выручка от рекламных агентств' and ws.cell(eb, 2).value.strip() == 'EBITDA после Сервисных услуг'
cur = [Decimal(str(ws.cell(rv, c).value)) for c in range(10, 22)]
ebitda = Decimal(str(round(wv.cell(eb, 5).value, 3)))
gap = TARGET - ebitda
new = [(v + gap * v / sum(cur)).quantize(Decimal('0.001'), ROUND_HALF_UP) for v in cur]
new[-1] += (sum(cur) + gap) - sum(new)
for c, v in zip(range(10, 22), new): ws.cell(rv, c).value = float(v)
wb.save(OUT)
print('EBITDA было', ebitda, 'gap', gap, '| выручка было', sum(cur), 'стало', sum(new))
print([float(v) for v in new])
