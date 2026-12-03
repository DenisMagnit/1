"""Backup KPI_Comm_102_1202_backup.docx for the FT forecast of E-com (Nov-Dec) on slides 2-7 (kpi_comm_ft_fc.py).

Base: the backup before the FT column (commit 5b7a1cc). Values from kpi_comm_ft_fc.py (values.json).
Usage: python3 -I kpi_comm_backup_patch_ftfc.py BASE.docx values.json OUT.docx
"""
import sys, copy, json, docx

IN, VALS, OUT = sys.argv[1:4]
J = json.load(open(VALS))
V, O, BU, TG, FACT, WF, FT = J['V'], J['O'], J['BU'], J['TG'], J['FACT'], J['WF'], J['FT']
FO_M, FX_M = J['FO_M'], J['FX_M']
NB = ' '
def f1(v):
    s = f'{abs(v):,.1f}'.replace(',', NB).replace('.', ',')
    return ('−' + s) if round(v, 1) < 0 else s
def pc(x):
    n = round(x * 100); return '0%' if n == 0 else (f'+{n}%' if n > 0 else f'−{-n}%')
d = docx.Document(IN)
P = d.paragraphs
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
def add_after(p, lead, rest):
    new = copy.deepcopy(p._p); p._p.addnext(new)
    q = docx.text.paragraph.Paragraph(new, p._parent); set_par(q, lead, rest); return q
def repl(obj, old, new):
    t = obj.text; assert old in t, (old, t[:120])
    (set_cell if hasattr(obj, 'paragraphs') and not hasattr(obj, 'runs') else lambda o, x: set_par(o, text=x))(obj, t.replace(old, new))
def find(prefix): return [p for p in P if p.text.startswith(prefix)][0]
num = lambda s: float(s.replace(NB, '').replace(' ', '').replace(',', '.').replace('−', '-').replace('+', ''))
def same(cell, v, k=''): assert abs(num(cell.text) - v) <= 0.11, (k, cell.text, v)
ft2 = lambda k: FT[k][10] + FT[k][11]
fts, ftn, ftt = ft2('Поставщики'), ft2('Не поставщики'), ft2('Итог')
ft10 = sum(FT['Итог'][:10])
oldS = O['ecom_S']['Nov'] + O['ecom_S']['Dec']; oldN = O['ecom_N']['Nov'] + O['ecom_N']['Dec']
MP_M = 9.8                                                              # old M+ (РН E-com) forecast a month, as in the deck before
w4, w5 = WF['4'], WF['5']
yr4 = [sum(x or 0 for x in a) for a in w4]; yr5 = [sum(x or 0 for x in a) for a in w5]
z = lambda x: 'в ФТ' if x is None else f1(x)

# ---------------- intro and sources
p1 = P[1]; set_par(p1, text=p1.text.replace('состояние на 02.12.2026.', 'состояние на 02.12.2026; прогноз E-com на ноябрь–декабрь — прогноз ФТ (ваше решение от 03.12).'))
t0 = d.tables[0]
assert t0.rows[1].cells[0].text.startswith('Мастер FP&A AdTech')
set_cell(t0.rows[1].cells[2], 'Слайды 1–2: общая выручка, BU, прогноз ноя–дек (кроме E-com). Слайд 3: прогноз ноября (кроме E-com), факт октября. '
         'Слайды 4–5: прогноз финтеха исключённого. Слайды 6–7: прогноз ноя–дек (кроме E-com)')
new_tr = copy.deepcopy(t0.rows[1]._tr); t0.rows[1]._tr.addnext(new_tr)
r = t0.rows[2]
set_cell(r.cells[0], 'Прогноз ФТ, E-Com_FC_102_1113 (лист E-COM)')
set_cell(r.cells[1], f'E-com по месяцам 2026: поставщики / не поставщики / итог. Янв–окт — факт ФТ ({f1(ft10)} за 10М), ноя–дек — прогноз: '
         f'итог {f1(FT["Итог"][10])} / {f1(FT["Итог"][11])}, поставщики {f1(FT["Поставщики"][10])} / {f1(FT["Поставщики"][11])}, '
         f'не поставщики {f1(FT["Не поставщики"][10])} / {f1(FT["Не поставщики"][11])}. У вас столбец назывался «Прогноз 10+2 для ФТ с учётом М+ и Финтех»: '
         'М+ и финтех в нём есть, но отдельно не выделены.')
set_cell(r.cells[2], 'Прогноз E-com на ноябрь–декабрь: слайды 2, 4, 6, 7; на слайде 3 — ноябрь, на слайде 5 — декабрь')

# ---------------- section 4: slide 2
set_par(find('10+2 = факт 10М (слайд 1)'), text='10+2 = факт 10М (слайд 1) + прогноз на ноябрь и декабрь: E-com — прогноз ФТ, остальное — мастер. '
        'Общая выручка — прогноз мастера, в котором APP заменён прогнозом ФТ. BU и таргет — за год.')
t2 = d.tables[2]
HOW = {'total_T': f'«10 PL» стр. 16 − стр. 15 − APP (стр. 5) + ФТ «Итог», ноя / дек. Было {f1(O["total_T"]["Nov"])} / {f1(O["total_T"]["Dec"])}. Не РН: «12 Сегменты» стр. 60–67 − «10 PL» стр. 82 (М+).',
       'total_S': f'Сегменты «Поставщики» − М+ − (APP − «Еком/Не поставщики») + ФТ «Поставщики». Было {f1(O["total_S"]["Nov"])} / {f1(O["total_S"]["Dec"])}. Не РН: «12 Сегменты» стр. 60, 61, 64, 65 − стр. 82.',
       'total_N': f'Сегменты «Не поставщики» − «Еком/Не поставщики» + ФТ «Не поставщики». Было {f1(O["total_N"]["Nov"])} / {f1(O["total_N"]["Dec"])}. Не РН: «12 Сегменты» стр. 62, 63, 66, 67.',
       'ecom_T': f'Прогноз ФТ «Итог». Было APP «10 PL» стр. 5: {f1(O["ecom_T"]["Nov"])} / {f1(O["ecom_T"]["Dec"])}. Не РН: «10 PL» стр. 72.',
       'ecom_S': f'ФТ «Поставщики». Было APP − не поставщики: {f1(O["ecom_S"]["Nov"])} / {f1(O["ecom_S"]["Dec"])}. Не РН стр. 72 — целиком сюда.',
       'ecom_N': f'ФТ «Не поставщики». Было — сегменты «Еком/Не поставщики» («13 Для слайда» стр. 15 + 16): {f1(O["ecom_N"]["Nov"])} / {f1(O["ecom_N"]["Dec"])}.'}
for i, k in enumerate(['total_T', 'total_S', 'total_N', 'ecom_T', 'ecom_S', 'ecom_N']):
    row = t2.rows[1 + i].cells; v = V[k]; b, w = v['YR'], v['YR'] + v['RYR']
    same(row[1], v['10M'], k); same(row[5], v['RYR'], k)
    set_cell(row[2], f1(v['Nov'])); set_cell(row[3], f1(v['Dec'])); set_cell(row[4], f1(b)); set_cell(row[6], f1(w))
    set_cell(row[9], f'{pc(b / BU[k] - 1)} / {pc(w / BU[k] - 1)}')
    if k in TG: set_cell(row[10], f'{pc(b / TG[k] - 1)} / {pc(w / TG[k] - 1)}')
    set_cell(row[11], HOW[k])
pb = find('РН E-com 10+2 — смешанная база')
set_par(pb, 'РН E-com 10+2', f' — факт 10М по РН ({f1(V["ecom_T"]["10M"])}) + прогноз ФТ на ноя–дек ({f1(ftt)}). База у ФТ тоже по РН: факт ФТ за 10М {f1(ft10)}. '
        f'Прогноз мастера (APP) был {f1(O["ecom_T"]["Nov"] + O["ecom_T"]["Dec"])}: поставщики {f1(oldS)}, не поставщики {f1(oldN)}; у ФТ — {f1(fts)} и {f1(ftn)}.')
q = add_after(pb, 'Не поставщики 10+2 выросли', f': общая {f1(O["total_N"]["YR"])} → {f1(V["total_N"]["YR"])}, E-com {f1(O["ecom_N"]["YR"])} → {f1(V["ecom_N"]["YR"])} — '
              f'прогноз ФТ по не поставщикам E-com на ноя–дек {f1(ftn)} против {f1(oldN)} у мастера. Похоже, М+ и финтех у ФТ — в не поставщиках: '
              f'{f1(oldN)} + наш прогноз М+ {f1(2 * MP_M)} + финтех подтверждённый {f1(2 * FO_M)} + исключённый {f1(2 * FX_M)} = {f1(oldN + 2 * (MP_M + FO_M + FX_M))}. Поставщики E-com, наоборот, ниже: {f1(fts)} против {f1(oldS)}.')
add_after(q, 'Возможный двойной счёт в общей выручке', f': прогноз мастера по 1С «ФинТех» ({f1(FO_M)} в месяц, {f1(2 * FO_M)} за ноя–дек) остался в не E-com («10 PL» стр. 13 Other, не поставщики). '
          'Если финтех есть в ФТ, он посчитан дважды. Так же М+ из ФТ попадает в общую выручку «без М+». Не вычитали: разбивки ФТ нет.')

# ---------------- section 5: slide 3
t3 = d.tables[3]
for i, k in enumerate(['total_T', 'total_S', 'total_N', 'ecom_T', 'ecom_S', 'ecom_N']):
    row = t3.rows[1 + i].cells; fc, fa = V[k]['Nov'], FACT[k]
    same(row[4], fa, k)
    set_cell(row[1], f1(fc)); set_cell(row[5], f'{round(fa / fc * 100)}%')
    set_cell(row[6], ('+' if fa - fc > 0 else '') + f1(fa - fc))
non = {g: O[f'total_{g}']['Nov'] - O[f'ecom_{g}']['Nov'] for g in 'STN'}
repl(t3.rows[1].cells[8], '(1 679,4 − 213,9).', f'(1 679,4 − 213,9 = {f1(O["total_T"]["Nov"])}) − APP {f1(O["ecom_T"]["Nov"])} + ФТ {f1(V["ecom_T"]["Nov"])}.')
repl(t3.rows[2].cells[8], 'Прогноз и факт октября: сегменты мастера «Поставщики» − М+.', f'Прогноз: не E-com {f1(non["S"])} + ФТ {f1(V["ecom_S"]["Nov"])}. Факт октября: сегменты мастера «Поставщики» − М+.')
repl(t3.rows[3].cells[8], 'Прогноз и факт октября: сегменты «Не поставщики».', f'Прогноз: не E-com {f1(non["N"])} + ФТ {f1(V["ecom_N"]["Nov"])}. Факт октября: сегменты «Не поставщики».')
repl(t3.rows[4].cells[8], 'Прогноз: APP за ноябрь;', f'Прогноз: ФТ за ноябрь (было APP {f1(O["ecom_T"]["Nov"])});')
repl(t3.rows[5].cells[8], 'Прогноз и факт октября: сегменты', f'Прогноз: ФТ «Поставщики» (было {f1(O["ecom_S"]["Nov"])}). Факт октября: сегменты')
repl(t3.rows[6].cells[8], 'Сегменты «Еком/Не поставщики» (стр. 15 + 16).', f'Прогноз: ФТ «Не поставщики» (было {f1(O["ecom_N"]["Nov"])}). Факт октября: сегменты «Еком/Не поставщики» (стр. 15 + 16).')
ph = find('Заголовок: 1 341')
pt = round(FACT['total_T'] / V['total_T']['Nov'] * 100)
set_par(ph, 'Заголовок', ph.runs[1].text.replace('91% = 1 340,7 / 1 465,6.', f'{pt}% = 1 340,7 / {f1(V["total_T"]["Nov"])}. С прогнозом E-com из мастера было 91%.'))
assert f'{pt}%' in ph.text
pn = find('Не поставщики в ноябре')
set_par(pn, f'Не поставщики в ноябре — {round(FACT["total_N"] / V["total_N"]["Nov"] * 100)}% прогноза',
        f': E-com {f1(FACT["ecom_N"])} из {f1(V["ecom_N"]["Nov"])} — прогноз ФТ, по названию с М+ и финтехом, а в СУВД и РР финтеха нет; не E-com {f1(FACT["total_N"] - FACT["ecom_N"])} из {f1(non["N"])}.')
add_after(pn, f'Поставщики E-com — {round(FACT["ecom_S"] / V["ecom_S"]["Nov"] * 100)}% прогноза',
          f': заведено {f1(FACT["ecom_S"])} при прогнозе ФТ {f1(V["ecom_S"]["Nov"])}; у мастера было {f1(O["ecom_S"]["Nov"])}.')

# ---------------- section 6: slide 4
nb = lambda v: f'{round(v):,}'.replace(',', NB)
set_par(find('6. Слайд 4.'), text=f'6. Слайд 4. E-com 10+2: КПЭ {nb(yr4[0])} млн, с М+ и финтехом – до {nb(yr4[8])} млн руб.')
def fill_wf(t, w, yr, cols):
    for c, txt in zip(cols, ('Ноя (ФТ)', 'Дек (ФТ)')):
        if c is not None: set_cell(t.rows[0].cells[c], txt)
    for i in range(9):
        row = t.rows[1 + i].cells
        same(row[1], w[i][0], i); set_cell(row[1], f1(w[i][0]))
        set_cell(row[2], z(w[i][1])); set_cell(row[3], z(w[i][2])); set_cell(row[4], f1(yr[i]))
    for i in (0, 4, 6, 8): set_cell(t.rows[1 + i].cells[6], pc(yr[i] / 6100 - 1))
    set_cell(t.rows[2].cells[6], pc(yr[1] / 4831 - 1))
    for i in (3, 5, 7): set_cell(t.rows[1 + i].cells[6], f'{round(yr[i] / yr[0] * 100)}% к КПЭ')
fill_wf(d.tables[4], w4, yr4, (2, 3))
b6 = [find(x) for x in ('Числа 10М', 'Таргеты:', '+ М+ (строка', '= E-com с М+', '+ Финтех подтверждённый —', '+ Финтех исключённый:', 'Округление:')]
set_par(b6[1], 'Таргеты', f': 6 100 — общая выручка E-com (ваше решение), на итоговых строках; 4 831 — поставщики E-com из «2026 Plan AdTech». '
        f'Отклонение поставщиков: {f1(yr4[1])} / 4 831 − 1 = {pc(yr4[1] / 4831 - 1)}.')
set_par(b6[2], '+ М+ (строка «М+ поставщики (РН E-com)»)', ': 10М 62,4 по коллегам (раньше было 45,5 — М+ на РН E-com из выгрузки доходов). '
        f'Ноябрь–декабрь — «в ФТ»: прогноз ФТ с учётом М+; прежний прогноз ({f1(MP_M)} в месяц) не прибавляем.')
set_par(b6[3], '= E-com с М+', f': 10М {f1(w4[4][0])} — «РН E-com» со слайда 1. За 10+2 — {f1(yr4[4])} = РН E-com на слайде 2: прогноз у обоих — ФТ. '
        f'У самого ФТ за 10+2 — {f1(sum(FT["Итог"]))}: их факт 10М ({f1(ft10)}) на {f1(w4[4][0] - ft10)} меньше нашего.')
set_par(b6[4], '+ Финтех подтверждённый', f' — 1С «ФинТех» июль–октябрь, 131,9: совпадает с коллегами до рубля («Размещение рекламы на сайте Магнит»). '
        f'Ноябрь–декабрь — «в ФТ» (раньше было {f1(FO_M)} в месяц, среднее авг–окт).')
set_par(b6[5], '+ Финтех исключённый', ': 10М 275,9 — у коллег «лояльность, которую убрали» (июнь 1,0, июль 3,5, август 23,5, сентябрь 65,0, октябрь 183,0), не в PL AdTech. '
        f'Раньше было 293,2 — весь 1С «М+» за август–октябрь, как исключено в мастере. Ноябрь–декабрь — {f1(FX_M)} в месяц по прежней базе (по базе коллег — 90,5): '
        f'это не выручка, поэтому прибавляем к ФТ. Если ФТ его уже включает, «со всем финтехом» — {nb(w4[8][0] + ftt)} (10М {f1(w4[8][0])} + ФТ {f1(ftt)}), а не {nb(yr4[8])}.')
set_par(b6[6], 'Округление', f': 10+2 считается из точных чисел, поэтому сумма округлённых может отличаться на 1: {nb(yr4[6])} + {nb(yr4[7])} = {nb(round(yr4[6]) + round(yr4[7]))}, '
        f'на слайде {nb(yr4[8])} ({f1(yr4[6])} + {f1(yr4[7])} = {f1(yr4[8])}); декабрь 938 + 259 = 1 197, итог 1 198 — у ФТ так же (938,43 + 259,45 = 1 197,88).')
add_after(b6[0], 'Ноябрь–декабрь — прогноз ФТ', f' (E-Com_FC_102_1113, лист E-COM, «с учётом М+ и Финтех»): поставщики {f1(FT["Поставщики"][10])} / {f1(FT["Поставщики"][11])}, '
          f'не поставщики {f1(FT["Не поставщики"][10])} / {f1(FT["Не поставщики"][11])}, итог {f1(FT["Итог"][10])} / {f1(FT["Итог"][11])} = {f1(ftt)}. '
          f'Стоит в строках основного КПЭ; «E-com с М+» и «с М+ и финтехом» на ноя–дек равны ФТ. Раньше — прогноз мастера (APP): {f1(O["ecom_T"]["Nov"])} / {f1(O["ecom_T"]["Dec"])}.')

# ---------------- section 7: slide 5
fill_wf(d.tables[5], w5, yr5, (None, 3))
set_par(find('Меняется только ноябрь'), 'Меняется только ноябрь', '; 10М и декабрь (прогноз ФТ) — как на слайде 4.')
set_par(find('Финтех за ноябрь'), 'Финтех за ноябрь', f' — прежний прогноз (подтверждённый {f1(FO_M)}, исключённый {f1(FX_M)}, среднее авг–окт): в СУВД и РР финтеха нет. '
        'В декабре М+ и финтех подтверждённый — внутри ФТ («в ФТ»), исключённый — прежний прогноз.')

# ---------------- section 8: slides 6-7
set_par(find('Ноябрь–декабрь — прогноз мастера (как на слайде 2)'), 'Ноябрь–декабрь', ' — как на слайде 2: E-com — прогноз ФТ (поставщики и не поставщики из файла ФТ); '
        'общая выручка — мастер, где APP заменён на ФТ; Instore — 345 / 345, поставщики / не поставщики по доле 10М. Не РН AdTech — прогноз мастера, как раньше.')
t7 = d.tables[7]
for ri, k in ((1, 'total_T'), (3, 'ecom_T')):
    row = t7.rows[ri].cells; set_cell(row[11], f1(V[k]['Nov'])); set_cell(row[12], f1(V[k]['Dec']))

# ---------------- FAQ
faq = d.tables[8]
def faq_row(i, qtext, atext): set_cell(faq.rows[i].cells[0], qtext); set_cell(faq.rows[i].cells[1], atext)
def faq_add(qtext, atext):
    faq._tbl.append(copy.deepcopy(faq.rows[-1]._tr)); faq_row(len(faq.rows) - 1, qtext, atext)
Q = [r.cells[0].text for r in faq.rows]
faq_row(Q.index('Почему E-com 10+2 на слайде 2 = 5 937, а на слайде 4 «с М+» = 5 956?'),
        f'Почему РН E-com 10+2 на слайде 2 = {nb(V["ecom_T"]["YR"])}, а КПЭ на слайде 4 = {nb(yr4[0])}?',
        f'КПЭ — без М+ за 10М (62,4). «E-com с М+» на слайде 4 = {nb(yr4[4])}, как РН E-com на слайде 2: прогноз ноя–дек у обоих — ФТ.')
pn_ = round(FACT['total_N'] / V['total_N']['Nov'] * 100)
faq_row(Q.index('Почему не поставщики в ноябре — 61% прогноза?'), f'Почему не поставщики в ноябре — {pn_}% прогноза?',
        f'Заведено {f1(FACT["total_N"])} из {f1(V["total_N"]["Nov"])}. Прогноз ФТ по не поставщикам E-com — {f1(V["ecom_N"]["Nov"])} (заведено {f1(FACT["ecom_N"])}): '
        f'в нём, по названию, М+ и финтех, а в СУВД и РР финтеха нет. Не E-com — {f1(FACT["total_N"] - FACT["ecom_N"])} из {f1(non["N"])}.')
i_ft = Q.index('Почему финтех не в основном КПЭ E-com?')
set_cell(faq.rows[i_ft].cells[1], faq.rows[i_ft].cells[1].text + ' На ноябрь–декабрь он внутри прогноза ФТ.')
faq_add('Почему прогноз E-com — не из мастера?', f'Ваше решение от 03.12: прогноз E-com на ноябрь–декабрь — ФТ (E-Com_FC_102_1113). Мастер давал {f1(O["ecom_T"]["Nov"] + O["ecom_T"]["Dec"])} '
        f'(поставщики {f1(oldS)}, не поставщики {f1(oldN)}), ФТ — {f1(ftt)} ({f1(fts)} и {f1(ftn)}).')
faq_add('Почему в строках М+ и финтеха на ноябрь–декабрь «в ФТ»?', f'Прогноз ФТ — с учётом М+ и финтеха, отдельно они не выделены. Прибавить наш прогноз (М+ {f1(MP_M)}, финтех {f1(FO_M)} в месяц) — '
        f'значит посчитать дважды. Финтех исключённый — не выручка, его прогноз ({f1(FX_M)} в месяц) прибавлен, как раньше.')

# ---------------- section 10
p76 = find('Наши прочтения')
set_par(p76, 'Наши прочтения, не подтверждённые источником', p76.runs[1].text.replace('Прогноз ноя–дек по строкам М+ и «финтех исключённый» — по прежней базе.',
        f'Прогноз ноя–дек по строке «финтех исключённый» — по прежней базе ({f1(FX_M)} в месяц); М+ и финтех подтверждённый — внутри прогноза ФТ.'))
assert 'внутри прогноза ФТ' in p76.text
set_par(find('Неполное соответствие баз'), 'Прогноз ФТ без разбивки',
        f': М+ и финтех внутри, сколько — неизвестно. (1) Общая выручка: прогноз мастера по 1С «ФинТех» ({f1(2 * FO_M)} за ноя–дек) остался в не E-com — '
        'если финтех есть в ФТ, он посчитан дважды; так же М+ из ФТ попадает в общую выручку «без М+». '
        f'(2) Слайды 4–5: если в ФТ есть и исключённый финтех, «со всем финтехом» завышен на {f1(2 * FX_M)}. '
        f'(3) Слайд 3: факт без финтеха против прогноза ФТ с финтехом — отсюда {round(FACT["ecom_N"] / V["ecom_N"]["Nov"] * 100)}% по не поставщикам E-com.')
d.save(OUT); print('saved', OUT)
