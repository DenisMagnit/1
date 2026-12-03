"""Backup for KPI_Comm_102_1203 (user's 6-slide version): the FT E-com slide is removed, December back to the master forecast
(November E-com stays FT). Patches the 1202 backup: drops the section of the removed slide (its general bullets move to
the E-com 02.12 slide), renumbers slides 5-7 -> 4-6, December values and texts, user's row labels.
Usage: python3 -I kpi_comm_backup_1203.py BACKUP_1202.docx values.json OUT.docx   (values.json from kpi_comm_dec_master.py)
"""
import sys, re, copy, json, docx
from docx.text.paragraph import Paragraph

IN, VALS, OUT = sys.argv[1:4]
J = json.load(open(VALS))
V, Wf, FT = J['V'], J['W'], J['FT']
MP_M, FO_M, FX_M = J['MP_M'], J['FO_M'], J['FX_M']
NB = ' '
def f1(v):
    s = f'{abs(v):,.1f}'.replace(',', NB).replace('.', ',')
    return ('−' + s) if round(v, 1) < 0 else s
def pc(x): n = round(x * 100); return '0%' if n == 0 else (f'+{n}%' if n > 0 else f'−{-n}%')
nb0 = lambda v: f'{round(v):,}'.replace(',', NB)
num = lambda s: float(s.replace(NB, '').replace(' ', '').replace(',', '.').replace('−', '-').replace('+', ''))
d = docx.Document(IN)
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
body = d.element.body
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
def find(prefix):
    x = [p for p in d.paragraphs if p.text.startswith(prefix)]; assert len(x) == 1, (prefix, len(x)); return x[0]
def repl_par(p, old, new):
    assert old in p.text, (old, p.text[:100])
    if len(p.runs) == 1: set_par(p, text=p.text.replace(old, new))
    else:
        lead = p.runs[0].text
        if old in lead: set_par(p, lead.replace(old, new), p.runs[1].text)
        else: set_par(p, lead, p.runs[1].text.replace(old, new))
def repl_cell(c, old, new): assert old in c.text, (old, c.text[:100]); set_cell(c, c.text.replace(old, new))
T = list(d.tables)
T_SRC, T_S2, T_S3, T_S4, T_S5, T_MON, T_FAQ = T[0], T[2], T[3], T[4], T[5], T[7], T[8]
assert T_S4.rows[0].cells[2].text == 'Ноя (ФТ)' and T_S5.rows[0].cells[2].text == 'Ноя на 02.12'

# ---------------- intro, definitions, sources
repl_par(d.paragraphs[1], 'KPI_Comm_102_1202 (7 слайдов), состояние на 02.12.2026; прогноз E-com на ноябрь–декабрь — прогноз ФТ (ваше решение от 03.12).',
         'KPI_Comm_102_1203 (6 слайдов), состояние на 02.12.2026. Прогноз E-com: ноябрь — прогноз, отданный ФТ; декабрь — наш обычный прогноз (мастер), ваше решение от 03.12.')
repl_par(find('«РН E-com» (слайды'), '(слайды 1–2, 4–7)', '(слайды 1–2, 4–6)')
set_cell(T_SRC.rows[1].cells[2], 'Слайды 2, 5, 6: общая выручка, BU, прогноз ноя–дек (кроме E-com в ноябре). Слайд 3: прогноз ноября (кроме E-com), факт октября. '
         'Слайд 4: прогноз декабря (E-com, М+, финтех)')
set_cell(T_SRC.rows[2].cells[2], 'Прогноз E-com на ноябрь: слайды 2, 3, 5, 6. Декабрь из файла ФТ не используется')
repl_cell(T_SRC.rows[3].cells[2], 'Слайды 1–2 и 6–7: строки направлений, «с не РН AdTech». Слайды 4–5: М+ и финтех', 'Слайды 1–2 и 5–6: строки направлений, «с не РН AdTech». Слайд 4: М+ и финтех')
repl_cell(T_SRC.rows[4].cells[2], 'слайды 4–5', 'слайд 4')
repl_cell(T_SRC.rows[5].cells[2], 'ноябрь на слайде 5', 'ноябрь на слайде 4')
repl_cell(T_SRC.rows[6].cells[2], 'Слайды 4–5', 'Слайд 4')

# ---------------- section 4: slide 2
set_par(find('10+2 = факт 10М (слайд 1)'), text='10+2 = факт 10М (слайд 1) + прогноз: E-com за ноябрь — прогноз, отданный ФТ; декабрь и всё остальное — мастер. '
        'Общая выручка за ноябрь — прогноз мастера, в котором APP заменён прогнозом ФТ. BU и таргет — за год.')
HOW = {'total_T': 'Ноябрь: «10 PL» стр. 16 − стр. 15 − APP (стр. 5) + ФТ «Итог» (было 1 465,6). Декабрь: стр. 16 − стр. 15. Не РН: «12 Сегменты» стр. 60–67 − «10 PL» стр. 82 (М+).',
       'total_S': 'Ноябрь: сегменты «Поставщики» − М+ − (APP − «Еком/Не поставщики») + ФТ «Поставщики» (было 1 327,5). Декабрь: сегменты «Поставщики» − М+. Не РН: «12 Сегменты» стр. 60, 61, 64, 65 − стр. 82.',
       'total_N': 'Ноябрь: сегменты «Не поставщики» − «Еком/Не поставщики» + ФТ «Не поставщики» (было 138,1). Декабрь: сегменты «Не поставщики». Не РН: «12 Сегменты» стр. 62, 63, 66, 67.',
       'ecom_T': 'Ноябрь: ФТ «Итог» (было APP 880,4). Декабрь: APP «10 PL» стр. 5 (метод SEASON_RUNRATE). Не РН: «10 PL» стр. 72.',
       'ecom_S': 'Ноябрь: ФТ «Поставщики» (было 805,0). Декабрь: APP − не поставщики. Не РН стр. 72 — целиком сюда.',
       'ecom_N': 'Ноябрь: ФТ «Не поставщики» (было 75,4). Декабрь: сегменты «Еком/Не поставщики» («13 Для слайда» стр. 15 + 16).'}
for i, k in enumerate(['total_T', 'total_S', 'total_N', 'ecom_T', 'ecom_S', 'ecom_N']):
    row = T_S2.rows[1 + i].cells; v = V[k]; b, w = v['YR'], v['YR'] + v['RYR']
    assert abs(num(row[2].text) - v['Nov']) < 0.11 and abs(num(row[1].text) - v['10M']) < 0.11, (k, row[2].text)
    set_cell(row[3], f1(v['Dec'])); set_cell(row[4], f1(b)); set_cell(row[6], f1(w))
    bu = num(row[7].text); set_cell(row[9], f'{pc(b / bu - 1)} / {pc(w / bu - 1)}')
    if row[8].text not in ('–', '-'): tg = num(row[8].text); set_cell(row[10], f'{pc(b / tg - 1)} / {pc(w / tg - 1)}')
    set_cell(row[11], HOW[k])
set_par(find('РН E-com 10+2 — факт 10М'), 'РН E-com 10+2', f' — факт 10М по РН ({f1(V["ecom_T"]["10M"])}) + ноябрь ФТ ({f1(V["ecom_T"]["Nov"])}) + декабрь мастера (APP {f1(V["ecom_T"]["Dec"])}). '
        f'База у ФТ тоже по РН: факт ФТ за 10М {f1(sum(FT["Итог"][:10]))}. Ноябрь у мастера был 880,4: поставщики 805,0, не поставщики 75,4; у ФТ — {f1(FT["Поставщики"][10])} и {f1(FT["Не поставщики"][10])}.')
p28 = find('Не поставщики 10+2 выросли')
set_par(p28, 'Не поставщики 10+2 выше прежнего', f': общая 1 206,9 → {f1(V["total_N"]["YR"])}, E-com 736,4 → {f1(V["ecom_N"]["YR"])} — прогноз ФТ по не поставщикам E-com '
        f'на ноябрь {f1(FT["Не поставщики"][10])} против 75,4 у мастера. Поставщики E-com в ноябре, наоборот, ниже: {f1(FT["Поставщики"][10])} против 805,0.')
set_par(find('Возможный двойной счёт'), 'Возможный двойной счёт в общей выручке за ноябрь', f': прогноз мастера по 1С «ФинТех» ({f1(FO_M)}) остался в не E-com («10 PL» стр. 13 Other, не поставщики). '
        'Если финтех есть в ФТ, он посчитан дважды. Так же М+ из ФТ попадает в общую выручку «без М+». Не вычитали: разбивки ФТ нет. В декабре этого нет — там прогноз мастера.')
new = copy.deepcopy(p28._p); find('Возможный двойной счёт')._p.addnext(new)
set_par(Paragraph(new, p28._parent), 'Округление', f': не поставщики E-com за 10+2 — {f1(V["ecom_N"]["YR"])}, ровно на середине; на слайде 866 в обоих столбцах. '
        f'Поэтому в столбце «с не РН AdTech» 5 113 + 866 = 5 979, а итог 5 978 ({f1(V["ecom_T"]["YR"] + V["ecom_T"]["RYR"])}).')

# ---------------- section 6 (removed slide 4): drop heading, table, FT bullets; keep general bullets for the E-com 02.12 slide
els, el = [], find('6. Слайд 4.')._p
while True:
    els.append(el); el = el.getnext()
    if el.tag == W + 'p' and ''.join(x.text or '' for x in el.iter(W + 't')).startswith('7. Слайд 5.'): break
txt = lambda e: ''.join(x.text or '' for x in e.iter(W + 't'))
KEEP = ('Числа 10М', 'Таргеты', '+ М+ (строка', '= E-com с М+', '+ Финтех подтверждённый', '+ Финтех исключённый', 'Округление', 'С не РН AdTech')
keep = [e for e in els if e.tag == W + 'p' and txt(e).startswith(KEEP)]
assert len(keep) == 8, [txt(e)[:20] for e in keep]
for e in els:
    if e not in keep: body.remove(e)
# ---------------- new section 6: slide 4 (E-com, November on 02.12)
set_par(find('7. Слайд 5.'), text='6. Слайд 4. E-com 10+2, ноябрь по данным на 02.12')
yr = [sum(a) for a in Wf]
set_cell(T_S5.rows[0].cells[3], 'Дек')
for i in range(9):
    row = T_S5.rows[1 + i].cells
    assert abs(num(row[1].text) - Wf[i][0]) < 0.11 and abs(num(row[2].text) - Wf[i][1]) < 0.11, (i, row[1].text, row[2].text)
    set_cell(row[3], f1(Wf[i][2])); set_cell(row[4], f1(yr[i]))
set_cell(T_S5.rows[6].cells[0], '+ Финтех подтверждённый в выручке'); set_cell(T_S5.rows[8].cells[0], '+ Финтех исключённый ранее (риск снят)')
for i in (0, 4, 6, 8): set_cell(T_S5.rows[1 + i].cells[6], pc(yr[i] / 6100 - 1))
set_cell(T_S5.rows[2].cells[6], pc(yr[1] / 4831 - 1))
for i in (3, 5, 7): set_cell(T_S5.rows[1 + i].cells[6], f'{round(yr[i] / yr[0] * 100)}% к КПЭ')
set_par(find('Меняется только ноябрь'), 'Ноябрь — данные на 02.12, декабрь — наш обычный прогноз',
        f': КПЭ — APP мастера {f1(Wf[0][2])} (поставщики {f1(Wf[1][2])} = APP − не поставщики, не поставщики {f1(Wf[2][2])} — сегменты «Еком/Не поставщики»); '
        f'М+ {f1(MP_M)}, финтех подтверждённый {f1(FO_M)}, исключённый {f1(FX_M)} — среднее авг–окт. С 03.12 до этой версии декабрь здесь был по ФТ.')
pfin = find('Финтех за ноябрь')
set_par(pfin, 'Финтех за ноябрь', f' — прогноз (подтверждённый {f1(FO_M)}, исключённый {f1(FX_M)}, среднее авг–окт): в СУВД и РР финтеха нет.')
anchor = pfin._p
for e in keep: anchor.addnext(e); anchor = e
P = lambda e: Paragraph(e, pfin._parent)
kp = {txt(e)[:12]: P(e) for e in keep}
g = lambda prefix: [P(e) for e in keep if txt(e).startswith(prefix)][0]
set_par(g('Таргеты'), 'Таргеты', f': 6 100 — общая выручка E-com (ваше решение), на итоговых строках; 4 831 — поставщики E-com из «2026 Plan AdTech». '
        f'Отклонение поставщиков: {f1(yr[1])} / 4 831 − 1 = {pc(yr[1] / 4831 - 1)}.')
set_par(g('+ М+ (строка'), '+ М+ (строка «М+ поставщики (РН E-com)»)', ': 10М 62,4 по коллегам (раньше было 45,5 — М+ на РН E-com из выгрузки доходов). '
        f'Ноябрь {f1(Wf[3][1])} — данные на 02.12; декабрь {f1(MP_M)} — среднее авг–окт М+ на РН E-com (по базе коллег было бы 6,3).')
set_par(g('= E-com с М+'), '= E-com с М+', f': 10М {f1(Wf[4][0])} — «РН E-com» со слайда 1. За 10+2 — {f1(yr[4])}; на слайде 2 РН E-com — {f1(V["ecom_T"]["YR"])}: '
        f'там ноябрь — прогноз ФТ ({f1(V["ecom_T"]["Nov"])}), здесь — заведено на 02.12 ({f1(Wf[4][1])}), и в декабре здесь есть прогноз М+ ({f1(MP_M)}).')
set_par(g('+ Финтех подтверждённый'), '+ Финтех подтверждённый в выручке', ' — 1С «ФинТех» июль–октябрь, 131,9: совпадает с коллегами до рубля («Размещение рекламы на сайте Магнит»). '
        f'Ноябрь и декабрь — {f1(FO_M)} в месяц (среднее авг–окт, метод мастера для Other).')
set_par(g('+ Финтех исключённый'), '+ Финтех исключённый ранее (риск снят)', ': подпись строки — ваша, от 03.12. 10М 275,9 — у коллег «лояльность, которую убрали» '
        '(июнь 1,0, июль 3,5, август 23,5, сентябрь 65,0, октябрь 183,0), не в PL AdTech. Раньше было 293,2 — весь 1С «М+» за август–октябрь, как исключено в мастере. '
        f'Ноябрь–декабрь — {f1(FX_M)} в месяц по прежней базе (по базе коллег — 90,5).')
set_par(g('Округление'), 'Округление', f': 10+2 считается из точных чисел, поэтому по строке финтеха исключённого 276 + 98 + 98 = 472, а на слайде +471 '
        f'({f1(Wf[7][0])} + {f1(Wf[7][1])} + {f1(Wf[7][2])} = {f1(yr[7])}). Остальные строки сходятся: например, 4 290 + 842 + 1 319 = 6 451.')

# ---------------- section 7: slides 5-6 (months)
set_par(find('8. Слайды 6–7.'), text='7. Слайды 5–6. Справочно: КПЭ коммерции по месяцам 2026')
repl_par(find('Те же строки и правила'), 'Слайд 6 — без не РН AdTech, слайд 7 — с не РН AdTech.', 'Слайд 5 — без не РН AdTech, слайд 6 — с не РН AdTech.')
set_par(find('Ноябрь–декабрь — как на слайде 2'), 'Ноябрь–декабрь', ' — как на слайде 2: E-com за ноябрь — прогноз ФТ (поставщики и не поставщики из файла ФТ), общая выручка за ноябрь — '
        'мастер, где APP заменён на ФТ; декабрь — мастер (E-com — APP, не поставщики — сегменты «Еком/Не поставщики»); Instore — 345 / 345, поставщики / не поставщики '
        'по доле 10М. Не РН AdTech — прогноз мастера.')
repl_par(find('Строка «Справочно: М+ поставщики» (внизу, серым) —'), 'на слайде 7', 'на слайде 6')
repl_par(find('М+ поставщики по месяцам'), 'на слайде 6 — первая строка, на слайде 7 — сумма двух строк', 'на слайде 5 — первая строка, на слайде 6 — сумма двух строк')
for ri, k in ((1, 'total_T'), (3, 'ecom_T')): set_cell(T_MON.rows[ri].cells[12], f1(V[k]['Dec']))

# ---------------- sections 8-9
set_par(find('9. Если спросят'), text='8. Если спросят')
set_par(find('10. Что держать в уме'), text='9. Что держать в уме')
Q = [r.cells[0].text for r in T_FAQ.rows]
i5 = [i for i, q in enumerate(Q) if q.startswith('Почему РН E-com 10+2 на слайде 2')][0]
set_cell(T_FAQ.rows[i5].cells[0], f'Почему РН E-com 10+2 на слайде 2 = {nb0(V["ecom_T"]["YR"])}, а «E-com с М+» на слайде 4 = {nb0(yr[4])}?')
set_cell(T_FAQ.rows[i5].cells[1], f'На слайде 4 ноябрь — заведено на 02.12 ({f1(Wf[4][1])} с М+), на слайде 2 — прогноз ФТ ({f1(V["ecom_T"]["Nov"])}). '
         f'В декабре на слайде 4 есть прогноз М+ ({f1(MP_M)}), на слайде 2 у М+ только факт.')
i10 = Q.index('Почему финтех не в основном КПЭ E-com?')
set_cell(T_FAQ.rows[i10].cells[1], 'Он на РН не E-com и с признаком «не поставщик». На слайде 4 показан отдельной строкой, чтобы был виден его эффект. '
         'В ноябрьском прогнозе ФТ (слайды 2, 3, 5, 6) он, по названию, внутри.')
i11 = Q.index('Сколько всего с М+ поставщиками?'); repl_cell(T_FAQ.rows[i11].cells[1], 'на слайдах 1, 2, 6, 7', 'на слайдах 1, 2, 5, 6')
i15 = Q.index('Почему прогноз E-com — не из мастера?')
set_cell(T_FAQ.rows[i15].cells[0], 'Почему прогноз E-com за ноябрь — ФТ, а за декабрь — мастер?')
set_cell(T_FAQ.rows[i15].cells[1], f'Ноябрь — прогноз, отданный ФТ (E-Com_FC_102_1113, «с учётом М+ и ФинТех»): {f1(V["ecom_T"]["Nov"])} (поставщики {f1(V["ecom_S"]["Nov"])}, '
         f'не поставщики {f1(V["ecom_N"]["Nov"])}); мастер давал 880,4 (805,0 и 75,4). Декабрь — наш обычный прогноз мастера ({f1(V["ecom_T"]["Dec"])}), ваше решение от 03.12; '
         f'ФТ на декабрь давал {f1(FT["Итог"][11])}.')
i16 = Q.index('Почему в строках М+ и финтеха на ноябрь–декабрь «в ФТ»?')
T_FAQ._tbl.remove(T_FAQ.rows[i16]._tr)
p80 = find('Наши прочтения')
repl_par(p80, 'На слайдах 4–5 М+ = 62,4', 'На слайде 4 М+ = 62,4')
repl_par(p80, 'Прогноз ноя–дек по строке «финтех исключённый» — по прежней базе (97,7 в месяц); М+ и финтех подтверждённый — внутри прогноза ФТ.',
         'Прогноз по строкам М+ и финтеха на слайде 4 — по прежней базе (среднее авг–окт).')
set_par(find('Прогноз ФТ без разбивки'), 'Прогноз ФТ без разбивки', ': касается только ноября. М+ и финтех внутри, сколько — неизвестно. '
        f'(1) Общая выручка за ноябрь: прогноз мастера по 1С «ФинТех» ({f1(FO_M)}) остался в не E-com — если финтех есть в ФТ, он посчитан дважды; '
        'так же М+ из ФТ попадает в общую выручку «без М+». (2) Слайд 3: факт без финтеха против прогноза ФТ с финтехом — отсюда 29% по не поставщикам E-com.')
# nothing about the removed slide or 7 slides must remain
left = [p.text[:80] for p in d.paragraphs if re.search(r'слайд(?:ах|е|ы|ов)? 7|Слайды? 6–7|в ФТ»|5 861|6 527', p.text)]
left += [c.text[:80] for t in d.tables for r in t.rows for c in r.cells if re.search(r'слайд(?:ах|е|ы)? 7|в ФТ|Дек \(ФТ\)', c.text)]
assert not left, left
d.save(OUT); print('saved', OUT)
