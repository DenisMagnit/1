"""Разводка PL по KPI: base of non-E-com suppliers in Nov-Dec without the catch-up of past months (user, 11.12).

Why the master base is negative: 4 suppliers (2025 marketing + AdTech on all РН, no AdTech) cross their 2025 level in the
December forecast; by the increment rule ('31 Инкремент', «Дельта Маркетинг+АТ 2025 к АТ 2026, тотал») their whole 2026
AdTech revenue becomes increment, incl. Jan-Oct already shown as base (fact months closed) -> the catch-up lands in Nov-Dec and
outweighs the regular base of the other suppliers; the master splits YTG by the aggregate ratio -> base slightly negative.
Chosen variant: base Nov / Dec = regular base only = sum over suppliers (not E-com) of max(0, revenue of the month - increment
of the month) from '31 Инкремент' (cumulative columns AT:BE / BG:BR); ADJ share of base 0; increment = total of the row pair
(unchanged) - base. Fact months, totals, OPEX, KPI rows untouched.
Usage: python3 -I pl_base_offline_1211.py PL_IN.xlsx MASTER.xlsx PL_OUT.xlsx
"""
import sys, openpyxl
from openpyxl.comments import Comment
from openpyxl.utils import column_index_from_string as ci

PL_IN, MASTER, PL_OUT = sys.argv[1:4]
wm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
w = wm['31 Инкремент']
num = lambda x: x if isinstance(x, (int, float)) else 0
c = lambda s: ci(s) - 1
rows = [r for r in w.iter_rows(min_row=5, max_row=5000, max_col=75, values_only=True) if r[1] == 'Поставщик' and r[3] != 'E-commerce']
tot = lambda r, col: num(r[c(col)])
base = {}
for m, (t0, t1, i0, i1) in {'L': ('BC', 'BD', 'BP', 'BQ'), 'M': ('BD', 'BE', 'BQ', 'BR')}.items():
    b = [(tot(r, t1) - tot(r, t0)) - (tot(r, i1) - tot(r, i0)) for r in rows]
    base[m] = round(sum(x for x in b if x > 0) / 1e6, 2)
    print(m, 'regular base', base[m], '| catch-up', round(sum(x for x in b if x < 0) / 1e6, 2))
wb = openpyxl.load_workbook(PL_IN)
ws = wb['Сегментный PL']
assert ws['A9'].value.strip() == 'Не еком/Поставщики/База' and ws['A10'].value.strip() == 'Не еком/Поставщики/Инкремент'
assert ws['L3'].value == 'Ноябрь' and ws['M3'].value == 'Декабрь'
for col in 'LM':
    b9, b10 = ws[f'{col}9'].value, ws[f'{col}10'].value
    total = round(b9 + b10, 2)
    ws[f'{col}9'] = base[col]; ws[f'{col}10'] = round(total - base[col], 2)
    print(col, 'было', b9, b10, '-> стало', ws[f'{col}9'].value, ws[f'{col}10'].value, '(сумма', total, ')')
old = ws['J5'].comment.text
new = old.replace('не E-com поставщики: база — прогноз мастера, остальное — инкремент',
                  'не E-com поставщики: база — обычная база поставщиков, ещё не превысивших уровень 2025 (мастер, «31 Инкремент»), '
                  'без переноса в инкремент базы янв–окт четырёх поставщиков, превышающих уровень 2025 в декабре; остальное — инкремент')
assert new != old
ws['J5'].comment = Comment(new, ws['J5'].comment.author or 'AdTech FP&A', width=ws['J5'].comment.width, height=ws['J5'].comment.height)
ws['L9'].comment = Comment('База ноя–дек без переноса прошлых месяцев: в мастере −1,37 / −1,40 (обычная база 65,5 / 54,0 '
                           'минус перенос в инкремент базы янв–окт 111 млн по 4 поставщикам, превышающим уровень 2025 в декабре).',
                           'AdTech FP&A', width=320, height=110)
wb.save(PL_OUT)
