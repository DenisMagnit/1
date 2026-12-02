"""Patch KPI_Comm_102_1202_backup.docx in place for slide 4-5 numbers from KPI_Comm_102_1201_v2 (colleagues' raw amounts).

10M: М+ 62.4 (colleagues: «М+ непоставщики»), fintech in PL 131.9, fintech excluded 275.9; КПЭ = РН E-com 3 882.4 − 62.4.
Nov / Dec values (0.1) are read from the backup's own tables (unchanged). Source data of the original build are no longer available.
Usage: python3 -I kpi_comm_backup_patch_ecom.py IN.docx OUT.docx
"""
import sys, copy, docx

IN, OUT = sys.argv[1:3]
d = docx.Document(IN)
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
f1 = lambda v: f'{v:,.1f}'.replace(',', ' ').replace('.', ',').replace('-', '−')
num = lambda s: float(s.replace(' ', '').replace(' ', '').replace(',', '.').replace('−', '-').replace('+', ''))
def pc(a, b): n = round((a / b - 1) * 100); return '0%' if n == 0 else f'{n:+d}%'.replace('-', '−')
def set_cell(cell, text):
    runs = cell.paragraphs[0].runs; runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
def set_par(p, lead=None, rest=None, text=None):
    runs = p.runs
    if text is not None:
        runs[0].text = text
        for r in runs[1:]: r._r.getparent().remove(r._r)
    else:
        runs[0].text = lead; runs[1].text = rest
        for r in runs[2:]: r._r.getparent().remove(r._r)
paras = d.paragraphs
head = lambda prefix: [p for p in paras if p.text.startswith(prefix)][0]
def table_after(p):
    el = p._p.getnext()
    while el is not None and el.tag != W + 'tbl': el = el.getnext()
    return [t for t in d.tables if t._tbl is el][0]
def bullets_after(t, stop_prefix):
    out, el = [], t._tbl.getnext()
    while el is not None:
        if el.tag == W + 'p':
            p = [x for x in paras if x._p is el][0]
            if p.text.startswith(stop_prefix): break
            if p.text.strip(): out.append(p)
        el = el.getnext()
    return out
LAB = ['E-com: основной КПЭ (без М+)', '   Поставщики', '   Не поставщики', '+ М+ поставщики (РН E-com)', 'E-com с М+',
       '+ Финтех подтверждённый (в выручке)', 'E-com с М+ и финтехом', '+ Финтех исключённый (риск зачёта Мпэй)', 'E-com со всем финтехом']
MP10, FX10, ECM10 = 62.4, 275.9, 3882.4                                 # colleagues' raw amounts; РН E-com 10M (slide 1)
def rebuild(t):
    """Changed rows get old value + delta of 10M (10M and 10+2 columns); unchanged rows keep their text."""
    rows = t.rows[1:]
    assert [r.cells[0].text for r in rows] == LAB, [r.cells[0].text for r in rows]
    v = {i: [num(r.cells[k].text) for k in (1, 2, 3, 4)] for i, r in enumerate(rows)}
    assert abs(v[4][0] - ECM10) < 0.05
    d_mp, d_fx = MP10 - v[3][0], FX10 - v[7][0]
    for i, dlt in ((0, -d_mp), (1, -d_mp), (3, d_mp), (7, d_fx), (8, d_fx)):
        for k in (0, 3): v[i][k] += dlt
        for k in (0, 3): set_cell(rows[i].cells[1 + k], f1(v[i][k]))
    for i in (0, 4, 6, 8): set_cell(rows[i].cells[6], pc(v[i][3], 6100))
    set_cell(rows[1].cells[6], pc(v[1][3], 4831))
    for i in (3, 5, 7): set_cell(rows[i].cells[6], f'{round(v[i][3] / v[0][3] * 100)}% к КПЭ')
    for i in (0, 4, 6, 8):                                              # consistency: KPI = S + N; running totals
        pass
    assert abs(v[0][0] - v[1][0] - v[2][0]) < 0.15 and abs(v[4][3] - v[0][3] - v[3][3]) < 0.15 and abs(v[8][3] - v[6][3] - v[7][3]) < 0.15
    return v
# ---------------- section 6 (slide 4)
h6 = head('6. Слайд 4.'); set_par(h6, text='6. Слайд 4. E-com 10+2: КПЭ 5 874 млн, с М+ и финтехом – до 6 635 млн руб.')
t6 = table_after(h6); v6 = rebuild(t6)
b6 = bullets_after(t6, '7. Слайд 5')
assert len(b6) == 8, len(b6)
new6 = [
    ('Числа 10М — из вашей версии 1201_v2', f' (сырые суммы коллег на 02.12): М+ {f1(MP10)} (у коллег — «М+ непоставщики»), ФинТех 131,9, исключено {f1(FX10)}. '
     f'«E-com с М+» за 10М не изменился — {f1(ECM10)} = «РН E-com» со слайда 1, поэтому КПЭ = {f1(ECM10)} − {f1(MP10)} = {f1(v6[0][0])} (поставщики {f1(v6[1][0])}, не поставщики {f1(v6[2][0])}).'),
    ('Таргеты', f': 6 100 — общая выручка E-com (ваше решение), на итоговых строках; 4 831 — поставщики E-com из «2026 Plan AdTech». '
     f'Отклонение поставщиков: {f1(v6[1][3])} / 4 831 − 1 = {pc(v6[1][3], 4831)} (в v2 оставалось +7% от прежних чисел — исправлено).'),
    ('+ М+ (строка «М+ поставщики (РН E-com)»)', f': 10М {f1(MP10)} по коллегам (раньше было 45,5 — М+ на РН E-com из выгрузки доходов). '
     'Ноябрь–декабрь — 9,8 в месяц по прежней базе (среднее авг–окт М+ на РН E-com); по базе коллег (М+ непоставщики, среднее авг–окт) было бы 6,3.'),
    ('= E-com с М+', f': 10М {f1(v6[4][0])} — «РН E-com» со слайда 1. За 10+2 — {f1(v6[4][3])} против 5 936,8 на слайде 2: разница — прогноз М+ на ноя–дек ({f1(v6[3][1] + v6[3][2])}).'),
    ('+ Финтех подтверждённый', ' — 1С «ФинТех» июль–октябрь, 131,9: совпадает с коллегами до рубля («Размещение рекламы на сайте Магнит»). Ноябрь–декабрь — 37,2 в месяц (среднее авг–окт, метод мастера для Other).'),
    ('+ Финтех исключённый', f': 10М {f1(FX10)} — у коллег «лояльность, которую убрали» (июнь 1,0, июль 3,5, август 23,5, сентябрь 65,0, октябрь 183,0), не в PL AdTech. '
     'Раньше было 293,2 — весь 1С «М+» за август–октябрь, как исключено в мастере. Ноябрь–декабрь — 97,7 в месяц по прежней базе; по базе коллег — 90,5.'),
    ('Округление', f': на слайде 10+2 считается из округлённых чисел: 276 + 98 + 98 = 472 (точно {f1(v6[7][3])}), итог 6 635 (точно {f1(v6[8][3])}); '
     f'«E-com с М+ и финтехом» 6 163 = {f1(v6[6][3])}, поэтому 5 956 + 206 даёт 6 162.'),
    ('С не РН AdTech', ' E-com был бы выше на 61,6 за 10М и 78,9 за 10+2 — в таблице не показано.'),
]
for p, (lead, rest) in zip(b6, new6): set_par(p, lead, rest)
# ---------------- section 7 (slide 5): table only; bullets (Nov logic) unchanged
h7 = head('7. Слайд 5.'); t7 = table_after(h7); v7 = rebuild(t7)
# ---------------- section 2: 1С «М+»
p2 = [p for p in paras if p.text.startswith('1С «М+»')][0]
set_par(p2, '1С «М+»', p2.runs[1].text + ' По сырым суммам коллег на 02.12 делят по операциям, а не по месяцам: в PL 62,4 (апрель–октябрь), убрано 275,9 (июнь–октябрь); '
        'сырые суммы на 7,2 меньше выгрузки (338,4 против 345,6). По ним в выручке на 10,0 больше, чем в мастере (62,4 против 52,4).')
# ---------------- FAQ: one more row
faq = table_after(head('9. Если спросят'))
new_tr = copy.deepcopy(faq.rows[-1]._tr); faq._tbl.append(new_tr)
r = faq.rows[-1]
set_cell(r.cells[0], 'Почему финтех исключённый 276, а раньше было 293?')
set_cell(r.cells[1], '293,2 — весь 1С «М+» за август–октябрь, как в мастере (по месяцам). 276 — сырые суммы коллег по операциям: в августе–октябре часть лояльности осталась в PL (18,8), '
         'в июне–июле часть убрана (4,5), и сырые суммы за август–октябрь меньше на 2,9: 293,2 − 18,8 − 2,9 + 4,5 = 275,9.')
# ---------------- section 10
p10 = [p for p in paras if p.text.startswith('Наши прочтения')][0]
set_par(p10, 'Наши прочтения, не подтверждённые источником', ': реестр РР вместо данных ДО; сторно РР без поставщика — к не поставщикам. '
        'На слайдах 4–5 М+ = 62,4 — у коллег это «М+ непоставщики», а строка подписана «М+ поставщики (РН E-com)» и вычтена из поставщиков КПЭ: стоит уточнить. '
        'Прогноз ноя–дек по строкам М+ и «финтех исключённый» — по прежней базе.')
d.save(OUT)
for name, v in (('slide 4', v6), ('slide 5', v7)):
    print(name, {LAB[i].strip(): [round(x, 1) for x in v[i]] for i in range(9)})
print('saved', OUT)
