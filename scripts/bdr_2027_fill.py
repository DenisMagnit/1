"""Fill the corporate БДР template (sheet 'Итого', тыс руб) with the AdTech budget 2027 (sheet 'P&L 2027', млн руб).

Scheme (user, 09.12):
  revenue  -> 'Выручка от рекламных агентств' (AC.PL.01008) = all 'Без формата' lines (DMP, Content factory, RMN) by month
              + 1 800 млн a year spread evenly (expected non-supplier revenue via agencies);
  COGS     -> 'Вознаграждения рекламным агентствам' (AC.PL.01436) = 'Вознаграждения креаторам' + 'Вознаграждения рекламным агентствам';
              'Расходы на маркетинг в сети интернет' is not transferred;
  OPEX     -> template leaf with the same name; 'Сервисный договор' -> block 'Сервисные услуги' by the structure
              of AdTech's corporate BU 2026 (master, sheet 'Ревизия BU (вход)'), as the 2026 amount (5,0 млн) was split there.
Values are written to the template's input rows (level 'list'); a sheet 'Мэппинг AdTech' lists every source line and checks.
Usage: python3 -I bdr_2027_fill.py budget.xlsx template.xlsx master.xlsx OUT.xlsx
"""
import sys, openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter as L

BUD, TPL, MASTER, OUT = sys.argv[1:5]
RA_EXTRA = 1800.0                                                   # млн руб a year, user input 09.12
# ---------------- budget 2027 (values)
bs = openpyxl.load_workbook(BUD, data_only=True)['P&L 2027']
assert [bs.cell(4, c).value for c in range(2, 15)] == ['янв', 'фев', 'мар', 'апр', 'май', 'июн', 'июл', 'авг', 'сен', 'окт', 'ноя', 'дек', '2027']
def brow(r, name):
    assert bs.cell(r, 1).value == name, (r, bs.cell(r, 1).value, name)
    v = [bs.cell(r, c).value or 0.0 for c in range(2, 14)]
    assert abs(sum(v) - (bs.cell(r, 14).value or 0)) < 1e-6, name
    return v
# (budget row, budget name, target PL_ID or None = not transferred / special, note)
REV = [(8, 'Без формата', 'Content factory'), (10, 'Без формата', 'DMP+ Analitycs'), (23, 'Без формата', 'RMN (Brand budgets call)')]
for r, n, parent in REV: assert bs.cell(r - 1, 1).value == parent, (r, bs.cell(r - 1, 1).value)
COGS = [(25, 'Расходы на маркетинг в сети интернет', None), (26, 'Вознаграждения креаторам', 'AC.PL.01436'), (27, 'Вознаграждения рекламным агентствам', 'AC.PL.01436')]
OPEX = [(30, 'Налоги и взносы, связанные с расходами на оплату труда (ФОТ)', 'AC.PL.01068'), (31, 'Индексация', 'AC.PL.01070'),
        (32, 'Оплата труда - постоянная часть', 'AC.PL.01062'), (33, 'Оплата труда - премии', 'AC.PL.01063'), (34, 'Оплата труда - отпускные', 'AC.PL.01064'),
        (35, 'Начисление резерва STI 100%, годовой бонус', 'AC.PL.01445'), (36, 'Начисление резерва STI 100%, квартальные бонусы', 'AC.PL.01448'),
        (38, 'Материальная помощь', 'AC.PL.01073'), (39, 'Затраты на корп. мероприятие кроме проезда и проживания', 'AC.PL.01079'),
        (40, 'ДМС и НС', 'AC.PL.01084'), (41, 'Подбор массовых позиций', 'AC.PL.01092'), (42, 'Подбор офисных позиций', 'AC.PL.01093'),
        (43, 'Расходы на внешнее обучение', 'AC.PL.01353'), (44, 'Развитие HR бренда', 'AC.PL.01497'),
        (45, 'Карты лояльности (мотивация сотрудников)', 'AC.PL.01371'), (46, 'Прочие компенсации и льготы', 'AC.PL.01075'),
        (47, 'Резерв на оплату отпусков', 'AC.PL.01069'), (49, 'PR/GR', 'AC.PL.01277'), (50, 'Организация бизнес-мероприятий для партнеров', 'AC.PL.01423'),
        (51, 'Маркетинговые исследования', 'AC.PL.01276'), (52, 'Маркетинг ВГО (не поставщики)', 'AC.PL.01379'),
        (54, 'Техподдержка и сопровождение программного обеспечения', 'AC.PL.01167'), (56, 'Аренда', None), (57, 'Сервисный договор', 'SERVICES'),
        (58, 'Рекламный сбор', 'AC.PL.01505'), (59, 'Командировочные - Проезд', 'AC.PL.01186'), (60, 'Командировочные - Проживание', 'AC.PL.01187'),
        (61, 'Командировочные - Суточные', 'AC.PL.01188'), (62, 'Представительские расходы', 'AC.PL.01189'), (63, 'Почтовые, курьерские услуги', 'AC.PL.01194')]
SUBTOT = {'COGS': (28, [26, 25, 27]), 'OPEX': (65, [r for r, _, _ in OPEX])}
for k, (rt, rs) in SUBTOT.items():
    tot = brow(rt, k)
    assert all(abs(sum(brow(r, bs.cell(r, 1).value)[m] for r in rs) - tot[m]) < 1e-6 for m in range(12)), k
# ---------------- template
wb = openpyxl.load_workbook(TPL); ws = wb['Итого']
assert ws['B2'].value == 'Тыс руб.' and [ws.cell(3, c).value.strip() for c in range(10, 22)] == ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя', 'Дек']
ROW = {}
for r in range(4, ws.max_row + 1):
    pid = (ws.cell(r, 3).value or '').strip()
    if pid: assert pid not in ROW, pid; ROW[pid] = r
is_list = lambda r: (ws.cell(r, 4).value or '').strip() == 'list'
for r in range(4, ws.max_row + 1):
    if is_list(r): assert all(ws.cell(r, c).value is None for c in range(10, 22)), ('template not empty', r)
# 'Сервисный договор': split as AdTech's corporate BU 2026 (master 'Ревизия BU (вход)', тыс руб, leaf rows of 'Сервисные услуги')
mw = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)['Ревизия BU (вход)']
bu26 = {r[3]: r[4] for r in mw.iter_rows(min_row=3, values_only=True) if r[1] == 'Бизнес-формат Рекламные технологии' and isinstance(r[4], (int, float))}
r0, r1 = ROW['AC.PL.01508'], ROW['AC.PL.01534']                          # 'Сервисные услуги' .. 'EBITDA после Сервисных услуг'
svc = [(r, bu26[ws.cell(r, 2).value]) for r in range(r0 + 1, r1) if is_list(r) and abs(bu26.get(ws.cell(r, 2).value, 0)) > 1e-9]
svc_tot = sum(v for _, v in svc)
assert abs(svc_tot - bu26['Сервисные услуги']) < 0.01, (svc_tot, bu26['Сервисные услуги'])
# ---------------- build lines: (source label, budget row, monthly млн, target row, how)
lines = []
for r, n, parent in REV: lines.append((f'{parent} / Без формата', r, brow(r, n), ROW['AC.PL.01008'], 'Выручка: «Без формата»'))
lines.append(('Ожидания по непоставщикам через РА (1 800 млн в год)', None, [RA_EXTRA / 12] * 12, ROW['AC.PL.01008'], 'Выручка: ваша вводная от 09.12, равномерно по месяцам'))
excluded = []
for r, n, pid in COGS + OPEX:
    v = brow(r, n)
    if pid is None:
        excluded.append((n, r, v)); continue
    if pid == 'SERVICES':
        for tr, w in svc: lines.append((n, r, [x * w / svc_tot for x in v], tr, f'Доля строки в «Сервисных услугах» BU 2026: {w / svc_tot * 100:.1f}%'.replace('.', ',')))
        continue
    tr = ROW[pid]; assert is_list(tr), pid
    lines.append((n, r, v, tr, 'Та же статья' if ws.cell(tr, 2).value.strip() == n else 'Вознаграждения креаторам + РА → одна статья' if pid == 'AC.PL.01436' else 'Сопоставление по смыслу'))
# write: sum by target row, тыс руб
acc = {}
for _, _, v, tr, _ in lines:
    if all(abs(x) < 1e-12 for x in v): continue
    a = acc.setdefault(tr, [0.0] * 12)
    for m in range(12): a[m] += v[m] * 1000
for tr, a in acc.items():
    for m in range(12): ws.cell(tr, 10 + m).value = round(a[m], 3)
# ---------------- mapping sheet
ms = wb.create_sheet('Мэппинг AdTech')
F = lambda **k: Font(name='Arial', size=9, **k)
hdr = ['Статья бюджета 2027 (лист «P&L 2027»)', 'Строка бюджета', 'Статья шаблона', 'PL_ID', 'Строка шаблона', 'Как перенесено'] + \
      ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя', 'Дек', 'Год']
ms['A1'] = 'Перенос бюджета AdTech 2027 в шаблон БДР, тыс руб. (в бюджете — млн руб., здесь × 1 000)'; ms['A1'].font = F(b=True)
for c, h in enumerate(hdr, 1):
    x = ms.cell(3, c, h); x.font = F(b=True); x.fill = PatternFill('solid', fgColor='D9D9D9'); x.alignment = Alignment(wrap_text=True, vertical='center')
row = 4
for lab, br, v, tr, how in lines:
    vals = [lab, br, ws.cell(tr, 2).value.strip(), ws.cell(tr, 3).value.strip(), tr, how] + [x * 1000 for x in v]
    for c, x in enumerate(vals, 1): ms.cell(row, c, x).font = F()
    ms.cell(row, 19, f'=SUM(G{row}:R{row})').font = F()
    row += 1
first, last = 4, row - 1
row += 1
ms.cell(row, 1, 'Не переносится').font = F(b=True); row += 1
for n, br, v in excluded:
    vals = [n, br, '—', '—', None, 'Не переносится (по вашей схеме)' if n.startswith('Расходы на маркетинг') else 'Нули в бюджете'] + [x * 1000 for x in v]
    for c, x in enumerate(vals, 1): ms.cell(row, c, x).font = F(i=True)
    ms.cell(row, 19, f'=SUM(G{row}:R{row})').font = F(i=True); row += 1
row += 1
ms.cell(row, 1, 'Проверки: мэппинг = шаблон по каждой заполненной статье и по итогам').font = F(b=True); row += 1
for c, h in enumerate(['', '', 'Статья шаблона', 'PL_ID', 'Строка', 'Год по мэппингу', 'Год в шаблоне', 'Разница'], 1):
    ms.cell(row, c, h).font = F(b=True)
row += 1
for tr in sorted(acc):
    ms.cell(row, 3, ws.cell(tr, 2).value.strip()).font = F(); ms.cell(row, 4, ws.cell(tr, 3).value.strip()).font = F(); ms.cell(row, 5, tr).font = F()
    ms.cell(row, 6, f'=SUMIFS($S${first}:$S${last},$E${first}:$E${last},E{row})').font = F()
    ms.cell(row, 7, f"='Итого'!E{tr}").font = F(color='008000')
    ms.cell(row, 8, f'=F{row}-G{row}').font = F(); row += 1
row += 1
budget_tot = {'Выручка (в шаблоне — «Выручка от рекламных агентств»)': ("=SUMIFS($S${0}:$S${1},$E${0}:$E${1},{2})".format(first, last, ROW['AC.PL.01008']), ROW['AC.PL.01008']),
              'COGS: вознаграждения креаторам и РА': ("=SUMIFS($S${0}:$S${1},$E${0}:$E${1},{2})".format(first, last, ROW['AC.PL.01436']), ROW['AC.PL.01436']),
              'Операционные расходы (OPEX бюджета без «Сервисного договора»)': (f"={sum(brow(65, 'OPEX')) * 1000 - sum(brow(57, 'Сервисный договор')) * 1000}", ROW['AC.PL.01059']),
              'EBITDA': (None, ROW['AC.PL.01224']),
              'Сервисные услуги («Сервисный договор»)': (f"={sum(brow(57, 'Сервисный договор')) * 1000}", ROW['AC.PL.01508']),
              'EBITDA после Сервисных услуг': (None, ROW['AC.PL.01534'])}
ms.cell(row, 1, 'Итоги, тыс руб.').font = F(b=True); ms.cell(row, 6, 'Бюджет по схеме').font = F(b=True)
ms.cell(row, 7, 'Шаблон').font = F(b=True); ms.cell(row, 8, 'Разница').font = F(b=True); row += 1
top = row
for k, (f, tr) in budget_tot.items():
    ms.cell(row, 1, k).font = F(); ms.cell(row, 5, tr).font = F()
    if k == 'EBITDA': f = f'=F{top}+F{top + 1}+F{top + 2}'
    if k == 'EBITDA после Сервисных услуг': f = f'=F{top + 3}+F{top + 4}'
    ms.cell(row, 6, f).font = F(); ms.cell(row, 7, f"='Итого'!E{tr}").font = F(color='008000'); ms.cell(row, 8, f'=F{row}-G{row}').font = F(); row += 1
for c in range(6, 9):
    for r in range(top, row): ms.cell(r, c).number_format = '#,##0.000;-#,##0.000;-'
for r in range(first, row):
    for c in range(7, 20): ms.cell(r, c).number_format = '#,##0.000;-#,##0.000;-'
for c, w in zip(range(1, 20), [52, 9, 44, 13, 9, 40] + [12] * 13): ms.column_dimensions[L(c)].width = w
ms.freeze_panes = 'G4'
wb.save(OUT)
print('filled rows:', {ws.cell(tr, 2).value.strip(): round(sum(a), 1) for tr, a in acc.items()})
print('services 2026 split:', [(ws.cell(tr, 2).value.strip(), round(w / svc_tot, 4)) for tr, w in svc])
print('saved', OUT)
