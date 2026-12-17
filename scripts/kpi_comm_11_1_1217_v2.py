"""KPI_Comm 11+1 (17.12), round 3 - on top of the user's edited deck (footnotes, headers, slide 4 plan-vs-forecast columns kept).

User, 17.12:
 1) Fintech in the total: the total rows of slides 1, 2, 6, 7 = master segments, and the master's revenue includes 1С ФинТех
    (Jul-Nov 163 млн; the December forecast of the stress master has the 1С run-rate 50,7 млн with it). Label in brackets:
    'Общая выручка (без М+, вкл ФинТех)'. Slides 3-4 state 1С / ФинТех in the column headers - not changed.
 2) Commerce plan for E-com in December: non-suppliers 199,2 -> 120 млн (suppliers 900). Slide 4: plan and the user's
    'plan vs forecast' deviations; slide 5: plan column, 11+1 by plan, deviations from the target.
 3) E-com revenue steps (slide 5) + the add-ons of master sheet '11a Еком' ('Дополнительный доход'): e-com income on non-RN
    AdTech and the year-model marking (December 280), total 'E-com с дополнительным доходом'. December add-ons go to both
    December columns, as fintech. Fintech in December = '11a Еком' 39,3 in both columns (user, 17.12; was 37).
Usage: python3 -I kpi_comm_11_1_1217_v2.py USER_DECK.pptx MASTER_v5.xlsx SVOD_1217.xlsx OUT.pptx
"""
import sys, re, copy, collections, openpyxl
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

DECK, MASTER, SVOD, OUT = sys.argv[1:5]
NOV = 10
PLAN = {'S': 900.0, 'N': 120.0}
# ---------------- master v5
wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
E = {r[1]: r[2:9] for r in wb['11a Еком'].iter_rows(min_row=1, max_row=40, max_col=9, values_only=True) if r[1]}
assert list(E['Дополнительный доход'][:6]) == ['7М', 'Авг', 'Сен', 'Окт', 'Ноя', 'Дек']
m10 = lambda k: sum(E[k][:4]); mN = lambda k: E[k][4]; mD = lambda k: E[k][5]
FT, NR, MK = 'ФинТех', 'Доход e-com на не РН AdTech', 'Маркировка на Еком по модели года'
assert abs(E['Итого дополнительный доход'][6] - (E[FT][6] + E[NR][6] + E[MK][6])) < 1e-6
rev = {}
for r in wb['10 PL'].iter_rows(min_row=4, max_row=40, max_col=16, values_only=True):
    if r[0] == 'Revenue' and r[1] == 'Выручка': rev[r[3]] = [(x or 0) / 1e6 for x in r[4:16]]
mp_ecom = rev['М+ поставщики на РН Еком'][NOV]
FACT = {k: v for k, v in zip(('S', 'N'), (E['Поставщики'][4], E['Не поставщики'][4]))}      # '11a Еком' Факт, Ноя (РН E-com)
assert [x for x in E['Факт'][:5]] == ['7М', 'Авг', 'Сен', 'Окт', 'Ноя']
# '11a Еком' rows 13-14 are the second 'Поставщики' / 'Не поставщики' keys -> read them by position
rows = list(wb['11a Еком'].iter_rows(min_row=13, max_row=14, min_col=2, max_col=9, values_only=True))
assert [r[0] for r in rows] == ['Поставщики', 'Не поставщики']
fs, fn_ = rows[0][5], rows[1][5]                                                    # November fact, РН E-com incl. M+
# ---------------- December as it is: СУВД on 17.12 + РР outside СУВД on 16.12 (as kpi_comm_11_1_1217.py)
grp = lambda rn: ('E-com' if str(rn).startswith('E-Commerce') else 'М+' if 'М-плюс' in str(rn) else 'AdTech' if str(rn).startswith('AdTech_') else 'не AdTech')
ws = openpyxl.load_workbook(SVOD, read_only=True, data_only=True)
SU = [r for r in ws['Прогн_Дек'].iter_rows(min_row=4, values_only=True) if r[0] in ('ШС', 'БОНУС') and isinstance(r[5], (int, float))]
su_ku = {str(r[4]) for r in SU}
PPX = [r for r in ws['PP'].iter_rows(min_row=4, values_only=True) if (r[0] or r[1]) and str(r[15]) not in su_ku]
DV = collections.Counter()
for r in SU: DV[(grp(r[2]), 'N' if r[6] == 'Не поставщик' else 'S')] += r[5] / 1e6
pp_flag = lambda r: 'N' if r[0] == 'Внешние КА' or (r[0] == 'Сторно' and not r[4]) else 'S'
for r in PPX: DV[(grp(r[16]), pp_flag(r))] += (r[11] or 0) / 1e6
d_s, d_n = DV[('E-com', 'S')], DV[('E-com', 'N')]

# ---------------- pptx helpers
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda s: s.replace('\xa0', ' ').strip()
def fmt(v, sign=False):
    n = int(v + 0.5) if v >= 0 else -int(-v + 0.5)
    t = f'{abs(n):,}'.replace(',', '\xa0'); t = ('-' + t) if n < 0 else t
    return ('+' + t) if sign and n > 0 else t
def fpct(x): n = round(x * 100); return '0%' if n == 0 else f'{n:+d}%'
def colour(x):
    n = round(x * 100)
    return 'F4A6A6' if n < -5 else 'A8DBB0' if n > 5 else 'FFD9D9' if n < 0 else 'DDF2DD' if n > 0 else ('FFD9D9' if x < 0 else 'DDF2DD')
def num(cell):
    t = norm(cell.text).replace(' ', '').replace('+', '')
    return 0 if t in ('-', '') else int(t)
log = []
def put(cell, text, fill=None, sn=None):
    was = norm(cell.text)
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    if not runs:                                                                    # empty cell (spacer copy): new run
        p_ = cell.text_frame.paragraphs[0]._p; r_ = etree.SubElement(p_, qn('a:r')); etree.SubElement(r_, qn('a:rPr')); etree.SubElement(r_, qn('a:t'))
        end = p_.find(qn('a:endParaRPr'))
        if end is not None: p_.remove(end); p_.append(end)
        runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    if fill:
        pr = cell._tc.find(qn('a:tcPr'))
        old = [e for e in pr if e.tag in (qn('a:noFill'), qn('a:solidFill'))]
        el = etree.Element(qn('a:solidFill')); etree.SubElement(el, qn('a:srgbClr')).set('val', fill)
        if old: old[0].addprevious(el); pr.remove(old[0])
        else: pr.insert(0, el)
    if sn and was != norm(text): log.append((sn, was, norm(text)))
def gf(sl): return [sh for sh in sl.shapes if sh.has_table][0]
def set_text(sh, text):
    pr = sh.text_frame.paragraphs[0]
    for r in pr.runs[1:]: r._r.getparent().remove(r._r)
    pr.runs[0].text = text

p = Presentation(DECK); SL = list(p.slides); assert len(SL) == 7
# ================= 1) fintech in the total: label of the total row on slides 1, 2, 6, 7
for si in (0, 1, 5, 6):
    c = gf(SL[si]).table.cell(2, 0)
    assert norm(c.text) == 'Общая выручка (без М+)', c.text
    runs = [r for pp in c.text_frame.paragraphs for r in pp.runs]
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0].text = 'Общая выручка'                                                  # brackets on the 2nd line (one line does not fit)
    r2 = copy.deepcopy(runs[0]._r); br = etree.Element(qn('a:br')); br.append(copy.deepcopy(runs[0]._r.find(qn('a:rPr'))))
    runs[0]._r.addnext(br); br.addnext(r2)
    sz = int(runs[0]._r.find(qn('a:rPr')).get('sz'))
    r2.find(qn('a:rPr')).set('sz', str(sz - 200)); r2.find(qn('a:t')).text = '(без М+, вкл ФинТех)'
    log.append((si + 1, 'Общая выручка (без М+)', 'Общая выручка (без М+, вкл ФинТех)'))
# ================= 2) slide 4: commerce plan, non-suppliers 120
t4 = gf(SL[3]).table
assert [norm(t4.cell(0, c).text) for c in (1, 7, 8, 9)] == ['Прогноз ( по Еком = отдали ФТ, вкл М+ и ФинТех)', 'План коммерции (E-com)',
                                                           'Откл. плана от прогноза, %', 'Откл. плана от прогноза, млн']
assert [norm(t4.cell(r, 0).text) for r in (4, 5, 6)] == ['E-com', 'Поставщики', 'Не поставщики']
for r, pl_ in ((4, PLAN['S'] + PLAN['N']), (5, PLAN['S']), (6, PLAN['N'])):
    fc = num(t4.cell(r, 1))
    if r == 5: assert (norm(t4.cell(r, 8).text), num(t4.cell(r, 9))) == (fpct(pl_ / fc - 1), round(pl_ - fc))   # user's formula: plan vs forecast
    put(t4.cell(r, 7), fmt(pl_), sn=4); put(t4.cell(r, 8), fpct(pl_ / fc - 1), sn=4); put(t4.cell(r, 9), fmt(pl_ - fc, sign=True), sn=4)
# ================= 2-3) slide 5
g5 = gf(SL[4]); t5 = g5.table
L5 = [norm(t5.cell(r, 0).text) for r in range(15)]
assert L5[2] == 'E-com: основной КПЭ (без М+ и финтех)' and L5[6] == '+ М+ поставщики (РН E-com)' and L5[7] == 'E-com с М+'
assert L5[11] == '+ Финтех подтверждённый в выручке' and L5[12] == 'E-com с М+ и финтехом' and L5[5] == L5[10] == ''
assert [norm(t5.cell(1, c).text) for c in (1, 2, 3, 4, 5, 6, 8, 9, 10)] == ['10М', 'Ноя, факт', 'Дек, СУВД + РР на 17.12', 'Дек, план коммерции',
                                                                            '11+1, дек на 17.12', '11+1, дек план', '2026', 'дек на 17.12', 'дек план']
assert num(t5.cell(11, 3)) == num(t5.cell(11, 4)) == 37
ft_dec = mD(FT)                                                                     # December fintech = '11a Еком' 39,3 (user, 17.12)
assert num(t5.cell(11, 1)) == round(m10(FT)) and num(t5.cell(11, 2)) == round(mN(FT))           # fintech row = '11a Еком'
# new rows: spacer, two add-ons (copies of the fintech row), total (copy of 'E-com с М+ и финтехом')
tbl = t5._tbl; trs = tbl.findall(qn('a:tr'))
new = [copy.deepcopy(trs[10]), copy.deepcopy(trs[11]), copy.deepcopy(trs[11]), copy.deepcopy(trs[12])]
for tr in new: tbl.append(tr)
t5 = g5.table
put(t5.cell(16, 0), f'+ {NR}*'); put(t5.cell(17, 0), f'+ {MK}'); put(t5.cell(18, 0), 'E-com с дополнительным доходом')
# values
nov = {3: fs - mp_ecom, 4: fn_, 6: mp_ecom, 11: mN(FT)}
dec = {3: d_s, 4: d_n, 6: 0.0, 11: ft_dec}
pln = {3: PLAN['S'], 4: PLAN['N'], 6: 0.0, 11: ft_dec}
add = {16: (m10(NR), mN(NR), mD(NR), mD(NR)), 17: (m10(MK), mN(MK), mD(MK), mD(MK))}
for D in (nov, dec, pln):
    D[8], D[9] = D[3] + D[6], D[4]; D[13], D[14] = D[8], D[9] + D[11]
    D[2], D[7], D[12] = D[3] + D[4], D[8] + D[9], D[13] + D[14]
for r, (a10, an, ad, ap) in add.items(): nov[r], dec[r], pln[r] = an, ad, ap
nov[18], dec[18], pln[18] = nov[12] + nov[16] + nov[17], dec[12] + dec[16] + dec[17], pln[12] + pln[16] + pln[17]
assert abs(nov[7] - (fs + fn_)) < 1e-6 and abs(nov[18] - E['Еком с дополнительным доходом'][4]) < 1e-6     # November = '11a Еком'
b10 = {r: num(t5.cell(r, 1)) for r in (2, 3, 4, 6, 7, 8, 9, 11, 12, 13, 14)}
b10[16], b10[17] = m10(NR), m10(MK); b10[18] = b10[12] + b10[16] + b10[17]
res5 = {}
for r in (2, 3, 4, 6, 7, 8, 9, 11, 12, 13, 14, 16, 17, 18):
    sign = r in (6, 11, 16, 17)
    y_d, y_p = b10[r] + nov[r] + dec[r], b10[r] + nov[r] + pln[r]
    sf = lambda v: fmt(v, sign) if (round(v) or not sign) else '0'
    if r in (16, 17, 18): put(t5.cell(r, 1), sf(b10[r]), sn=5)
    put(t5.cell(r, 2), sf(nov[r]), sn=5); put(t5.cell(r, 3), sf(dec[r]), sn=5); put(t5.cell(r, 4), sf(pln[r]), sn=5)
    put(t5.cell(r, 5), sf(y_d), sn=5); put(t5.cell(r, 6), sf(y_p), sn=5)
    if norm(t5.cell(r, 8).text) != '-':
        tgt = num(t5.cell(r, 8))
        for c, x in ((9, y_d / tgt - 1), (10, y_p / tgt - 1)): put(t5.cell(r, c), fpct(x), colour(x), sn=5)
    res5[r] = (b10[r], nov[r], dec[r], pln[r], y_d, y_p)
# 10М of the fintech row is the deck's (131,9 in '11a Еком'); 10М of the total = deck's 'E-com с М+ и финтехом' + add-ons
# row heights: the table grows by 4 rows - data rows 310 896 -> 245 000 EMU, spacers 137 160 -> 91 440; bottom checked
for r, row in enumerate(t5.rows):
    if row.height == 310896: row.height = 245000
    elif row.height == 137160: row.height = 91440
g5.height = sum(row.height for row in t5.rows)
bottom = g5.top + g5.height
note1 = [sh for sh in SL[0].shapes if sh.name == 'Сноска не РН'][0]
assert bottom < note1.top - 40000, (bottom, note1.top)
sp = copy.deepcopy(note1._element)
ids = [int(e.get('id')) for e in SL[4].shapes._spTree.iter(qn('p:cNvPr'))]
cnv = sp.find('.//' + qn('p:cNvPr')); cnv.set('id', str(max(ids) + 1))
SL[4].shapes._spTree.append(sp)
assert norm([sh for sh in SL[4].shapes if sh.name == 'Сноска не РН'][0].text_frame.text) == norm(note1.text_frame.text)
title5 = [sh for sh in SL[4].shapes if sh.name == 'Текст 1'][0]
set_text(title5, f'E-com 11+1: КПЭ {fmt(res5[2][4])} млн с декабрём на 17.12, {fmt(res5[2][5])} млн – по плану коммерции; '
                 f'с доп. доходом – до {fmt(max(res5[18][4], res5[18][5]))} млн руб.')
# ================= language of every run (CLAUDE.md), file properties without names
for sl in p.slides:
    for sh in sl.shapes:
        tfs = [c.text_frame for row in sh.table.rows for c in row.cells] if sh.has_table else ([sh.text_frame] if sh.has_text_frame else [])
        for tf in tfs:
            for pa in tf.paragraphs:
                for ru in pa.runs:
                    if ru.text.strip(): ru._r.get_or_add_rPr().set('lang', lang(ru.text))
p.core_properties.author = ''; p.core_properties.last_modified_by = ''
p.save(OUT)
print('11a: FT', [round(x, 2) for x in E[FT]], '| NR', [round(x, 2) for x in E[NR]], '| MK', [round(x, 2) for x in E[MK]])
print('slide 5 (10М, Ноя, Дек 17.12, Дек план, 11+1 17.12, 11+1 план):')
for r, v in res5.items(): print(f'  {norm(t5.cell(r, 0).text)[:40]:42}', tuple(round(x, 1) for x in v))
print('table bottom', bottom, 'note top', note1.top)
for x in log: print(x)
print('saved', OUT)
