"""KPI_Comm 11+1 (17.12), round 4: January-October from Master_AT_Nov_v5 (user, 17.12), same definitions as November.

Slides 6-7: every month Jan-Nov from the master; 11М = sum of months; 11+1 = 11М + December as shown (forecast not changed).
  Base: total S / N = segments ('13 Для слайда') − M+ suppliers; РН E-com, Instore digital, DMP, Online+DMP = 'Расш_PL (вход)'
  ('Признак Ecom по РН' / 'Инвентарь', 'Признак поставщика'); M+ = '10 PL' М+ поставщики (+ на РН Еком).
  Non-RN AdTech: total = risk segments ('12 Сегменты' 60-67) − risk M+; directions = 'Расшифровка', 'Не РН AdTech, отражено в БиП'.
  Instore packages 95 (July) stay on top of Instore and the total.
Slides 1-2: = 11М / 11+1 of slides 6-7; BU and targets unchanged; deviations recomputed.
Slide 3: October reference column = master v5 on the November-fact basis (E-com without M+, M+ separate, incl. 1С).
Slide 5: 10М column from the master: РН E-com S / N ('Расш_PL'), M+ on E-com RN ('10 PL'), fintech and non-RN from '11a Еком';
  the rest of the slide recomputed as in kpi_comm_11_1_1217_v2.py.
Usage: python3 -I kpi_comm_11_1_1217_v3.py DECK.pptx MASTER_v5.xlsx SVOD_1217.xlsx OUT.pptx
"""
import sys, re, copy, collections, openpyxl
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

DECK, MASTER, SVOD, OUT = sys.argv[1:5]
NM = 11                                                                              # months Jan-Nov
MO = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']
PK = {6: 95.0}                                                                       # packages on top, July
PLAN = {'S': 900.0, 'N': 120.0}
# ---------------- master v5
wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
sd = {str(r[0]).strip(): [x or 0 for x in r[19:31]] for r in wb['13 Для слайда'].iter_rows(min_row=8, max_row=20, max_col=31, values_only=True)}
SEG = ['Еком/Поставщики/База', 'Еком/Поставщики/Инкремент', 'Еком/Не поставщики/База', 'Еком/Не поставщики/Инкремент',
       'Не еком/Поставщики/База', 'Не еком/Поставщики/Инкремент', 'Не еком/Не поставщики/База', 'Не еком/Не поставщики/Инкремент']
S_, N_ = SEG[0:2] + SEG[4:6], SEG[2:4] + SEG[6:8]
rev, risk = {}, {}
for r in wb['10 PL'].iter_rows(min_row=4, max_row=95, max_col=16, values_only=True):
    if r[0] == 'Revenue' and r[1] == 'Выручка': rev[r[3]] = [(x or 0) / 1e6 for x in r[4:16]]
    elif r[1] == 'Gross Revenue': rev['Gross'] = [(x or 0) / 1e6 for x in r[4:16]]
    elif r[0] == 'Риск' and r[1] == 'Выручка': risk[r[3]] = [(x or 0) / 1e6 for x in r[4:16]]
sg = {r[1]: [x or 0 for x in r[2:14]] for r in wb['12 Сегменты'].iter_rows(min_row=60, max_row=67, max_col=14, values_only=True)}
assert set(sg) == set(SEG)
PLR = collections.defaultdict(float); UOR = collections.defaultdict(float)
for r in wb['Расш_PL (вход)'].iter_rows(min_row=2, values_only=True):
    if isinstance(r[2], (int, float)): PLR[(MO.index(r[3]), r[0], r[4], r[5], r[6])] += r[2] / 1e6
for r in wb['Расшифровка'].iter_rows(min_row=12, values_only=True):
    if isinstance(r[5], (int, float)) and r[1] == 'Не РН AdTech, отражено в БиП' and str(r[2]).capitalize() in MO:
        UOR[(MO.index(str(r[2]).capitalize()), r[7], r[3])] += r[5] / 1e6
pl = lambda m, f: sum(v for k, v in PLR.items() if k[0] == m and f(*k[1:]))
uo = lambda m, f: sum(v for k, v in UOR.items() if k[0] == m and f(*k[1:]))
mp = [rev['М+ поставщики'][m] + rev['М+ поставщики на РН Еком'][m] for m in range(12)]
B, R = collections.defaultdict(lambda: [0.0] * NM), collections.defaultdict(lambda: [0.0] * NM)
for m in range(NM):
    B['tS'][m] = sum(sd[k][m] for k in S_) - mp[m]; B['tN'][m] = sum(sd[k][m] for k in N_)
    B['eS'][m] = pl(m, lambda src, inv, sup, ec: ec == 'Ecom' and sup == 'Поставщик'); B['eN'][m] = pl(m, lambda src, inv, sup, ec: ec == 'Ecom' and sup == 'Не поставщик')
    B['iS'][m] = pl(m, lambda src, inv, sup, ec: inv == 'Digital Instore' and sup == 'Поставщик'); B['iN'][m] = pl(m, lambda src, inv, sup, ec: inv == 'Digital Instore' and sup == 'Не поставщик')
    B['d'][m] = pl(m, lambda src, inv, sup, ec: inv == 'DMP'); B['o'][m] = pl(m, lambda src, inv, sup, ec: inv == 'Online+DMP'); B['m'][m] = mp[m]
    R['tS'][m] = sum(sg[k][m] for k in S_) - risk['М+'][m]; R['tN'][m] = sum(sg[k][m] for k in N_)
    R['eS'][m] = uo(m, lambda inv, sup: inv == 'E-comm' and sup == 'Поставщики'); R['eN'][m] = uo(m, lambda inv, sup: inv == 'E-comm' and sup == 'Не поставщики')
    R['iS'][m] = uo(m, lambda inv, sup: inv == 'Digital Instore' and sup == 'Поставщики'); R['iN'][m] = uo(m, lambda inv, sup: inv == 'Digital Instore' and sup == 'Не поставщики')
    R['d'][m] = uo(m, lambda inv, sup: inv == 'DMP'); R['o'][m] = uo(m, lambda inv, sup: inv == 'Online+DMP'); R['m'][m] = risk['М+'][m]
    B['pk'][m] = PK.get(m, 0.0); R['pk'][m] = 0.0
    # checks against the master
    assert abs(B['tS'][m] + B['tN'][m] - (rev['Gross'][m] - mp[m])) < 0.01, m
    assert abs(pl(m, lambda *a: True) - rev['Gross'][m]) < 0.01, m                      # Расш_PL month = Gross
    assert abs(B['eN'][m] - sum(sd[k][m] for k in SEG[2:4])) < 0.01, m                  # e-com non-suppliers = segments
    assert abs(sum(sg[k][m] for k in SEG) - sum(v[m] for v in risk.values())) < 0.01, m
for D in (B, R):
    for m in range(NM):
        D['tT'][m] = D['tS'][m] + D['tN'][m] + D['pk'][m]; D['eT'][m] = D['eS'][m] + D['eN'][m]; D['iT'][m] = D['iS'][m] + D['iN'][m] + D['pk'][m]
W = {k: [B[k][m] + R[k][m] for m in range(NM)] for k in list(B)}
mpe = rev['М+ поставщики на РН Еком']
E = {r[0]: r[1:] for r in wb['11a Еком'].iter_rows(min_row=31, max_row=36, min_col=2, max_col=9, values_only=True) if r[0]}
FT, NRE, MK = E['ФинТех'], E['Доход e-com на не РН AdTech'], E['Маркировка на Еком по модели года']
# ---------------- December as it is (slide 5), as kpi_comm_11_1_1217_v2.py
grp = lambda rn: ('E-com' if str(rn).startswith('E-Commerce') else 'М+' if 'М-плюс' in str(rn) else 'AdTech' if str(rn).startswith('AdTech_') else 'не AdTech')
ws = openpyxl.load_workbook(SVOD, read_only=True, data_only=True)
SU = [r for r in ws['Прогн_Дек'].iter_rows(min_row=4, values_only=True) if r[0] in ('ШС', 'БОНУС') and isinstance(r[5], (int, float))]
ku = {str(r[4]) for r in SU}
DV = collections.Counter()
for r in SU: DV[(grp(r[2]), 'N' if r[6] == 'Не поставщик' else 'S')] += r[5] / 1e6
for r in ws['PP'].iter_rows(min_row=4, values_only=True):
    if (r[0] or r[1]) and str(r[15]) not in ku:
        DV[(grp(r[16]), 'N' if r[0] == 'Внешние КА' or (r[0] == 'Сторно' and not r[4]) else 'S')] += (r[11] or 0) / 1e6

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
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    if fill:
        pr = cell._tc.find(qn('a:tcPr'))
        old = [e for e in pr if e.tag in (qn('a:noFill'), qn('a:solidFill'))]
        el = etree.Element(qn('a:solidFill')); etree.SubElement(el, qn('a:srgbClr')).set('val', fill)
        if old: old[0].addprevious(el); pr.remove(old[0])
        else: pr.insert(0, el)
    if sn and was != norm(text): log.append((sn, was, norm(text)))
def hdr(cell, main, sub=None):
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    small = [r for r in runs if r.font.size and r.font.size < runs[0].font.size]
    runs[0].text = main; keep = [runs[0]]
    if sub is not None: small[0].text = sub; keep.append(small[0])
    for r in runs:
        if all(r is not k for k in keep): r._r.getparent().remove(r._r)
table = lambda sl: [sh for sh in sl.shapes if sh.has_table][0].table
def set_text(sh, text):
    pr = sh.text_frame.paragraphs[0]
    for r in pr.runs[1:]: r._r.getparent().remove(r._r)
    pr.runs[0].text = text

p = Presentation(DECK); SL = list(p.slides); assert len(SL) == 7
KEY = {2: 'tT', 3: 'tS', 4: 'tN', 5: 'eT', 6: 'eS', 7: 'eN', 8: 'iT', 9: 'iS', 10: 'iN', 11: 'pk', 12: 'd', 13: 'o', 14: 'm'}
t1, t2, t6, t7 = table(SL[0]), table(SL[1]), table(SL[5]), table(SL[6])
OLD = {}
# ================= slides 6-7
for sn, t, D in ((6, t6, B), (7, t7, W)):
    assert [norm(t.cell(1, c).text) for c in range(1, 13)] == ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя' + ('*' if sn == 7 else ''), 'Дек']
    for r, k in KEY.items():
        OLD[(sn, r)] = [norm(t.cell(r, c).text) for c in range(1, 16)]
        for m in range(NM):
            if k == 'pk': put(t.cell(r, m + 1), fmt(95) if m in PK else '-', sn=sn); continue
            put(t.cell(r, m + 1), fmt(D[k][m]), sn=sn)
        y11 = sum(D[k]); dec = num(t.cell(r, 12))
        put(t.cell(r, 14), fmt(y11), sn=sn); put(t.cell(r, 15), fmt(y11 + dec), sn=sn)
# ================= slides 1-2: values = slides 6-7, deviations
for sn, t, col in ((1, t1, 14), (2, t2, 15)):
    for r, k in KEY.items():
        OLD[(sn, r)] = [norm(t.cell(r, c).text) for c in range(1, 10)]
        b, w = num(t6.cell(r, col)), num(t7.cell(r, col))
        bx, wx = sum(B[k]) + (num(t6.cell(r, 12)) if sn == 2 else 0), sum(W[k]) + (num(t7.cell(r, 12)) if sn == 2 else 0)
        assert abs(bx - b) <= 0.5 and abs(wx - w) <= 0.5
        put(t.cell(r, 1), fmt(bx), sn=sn); put(t.cell(r, 2), fmt(wx), sn=sn)
        if k in ('m', 'pk'): continue
        for base_c, cols in ((3, (6, 7)), (4, (8, 9))):
            if norm(t.cell(r, base_c).text) == '-': continue
            base = num(t.cell(r, base_c))
            for c, x in zip(cols, (bx / base - 1, wx / base - 1)): put(t.cell(r, c), fpct(x), colour(x), sn=sn)
# exact BU 11М / targets are on the slide rounded; deviations are recomputed from the rounded plan values (as before: ±0,5 млн)
# ================= slide 3: October reference column on the November-fact basis
t3 = table(SL[2]); O = 9
assert norm(t3.cell(0, 7).text) == 'Справочно: факт октябрь (искл М+ и ФинТех)'
eS_o, eN_o = B['eS'][O] - mpe[O], B['eN'][O]
OC = {1: B['tS'][O] + B['tN'][O], 2: B['tS'][O], 3: B['tN'][O], 4: eS_o + eN_o, 5: eS_o, 6: eN_o,
      7: B['tS'][O] + B['tN'][O] - eS_o - eN_o, 8: B['tS'][O] - eS_o, 9: B['tN'][O] - eN_o, 10: mp[O]}
OLD[(3, 7)] = [norm(t3.cell(r, 7).text) for r in range(1, 11)]
for r, x in OC.items(): put(t3.cell(r, 7), fmt(x), sn=3)
hdr(t3.cell(0, 7), 'Справочно: факт октябрь ', '(вкл 1С)')
# ================= slide 5: 10М from the master, the rest recomputed
t5 = table(SL[4])
L5 = [norm(t5.cell(r, 0).text) for r in range(len(t5.rows))]
assert L5[16:19] == ['+ Доход e-com на не РН AdTech*', '+ Маркировка на Еком по модели года', 'E-com с дополнительным доходом']
s10 = lambda k: sum(B[k][:10])
m10 = sum(mpe[:10])
b10 = {3: s10('eS') - m10, 4: s10('eN'), 6: m10, 11: sum(FT[:4]), 16: sum(NRE[:4]), 17: sum(MK[:4])}
nov = {3: B['eS'][10] - mpe[10], 4: B['eN'][10], 6: mpe[10], 11: FT[4], 16: NRE[4], 17: MK[4]}
dec = {3: DV[('E-com', 'S')], 4: DV[('E-com', 'N')], 6: 0.0, 11: FT[5], 16: NRE[5], 17: MK[5]}
pln = {3: PLAN['S'], 4: PLAN['N'], 6: 0.0, 11: FT[5], 16: NRE[5], 17: MK[5]}
for D in (b10, nov, dec, pln):
    D[8], D[9] = D[3] + D[6], D[4]; D[13], D[14] = D[8], D[9] + D[11]
    D[2], D[7], D[12] = D[3] + D[4], D[8] + D[9], D[13] + D[14]; D[18] = D[12] + D[16] + D[17]
assert abs(nov[18] - E['Еком с дополнительным доходом'][4]) < 1e-6 and abs(b10[7] - s10('eT')) < 1e-9
OLD[(5, 1)] = [norm(t5.cell(r, 1).text) for r in range(len(t5.rows))]
res5 = {}
for r in (2, 3, 4, 6, 7, 8, 9, 11, 12, 13, 14, 16, 17, 18):
    sign = r in (6, 11, 16, 17)
    sf = lambda v: fmt(v, sign) if (round(v) or not sign) else '0'
    y_d, y_p = b10[r] + nov[r] + dec[r], b10[r] + nov[r] + pln[r]
    for c, x in ((1, b10[r]), (2, nov[r]), (3, dec[r]), (4, pln[r]), (5, y_d), (6, y_p)): put(t5.cell(r, c), sf(x), sn=5)
    if norm(t5.cell(r, 8).text) != '-':
        tgt = num(t5.cell(r, 8))
        for c, x in ((9, y_d / tgt - 1), (10, y_p / tgt - 1)): put(t5.cell(r, c), fpct(x), colour(x), sn=5)
    res5[r] = (b10[r], nov[r], dec[r], pln[r], y_d, y_p)
set_text([sh for sh in SL[4].shapes if sh.name == 'Текст 1'][0],
         f'E-com 11+1: КПЭ {fmt(res5[2][4])} млн с декабрём на 17.12, {fmt(res5[2][5])} млн – по плану коммерции; '
         f'с доп. доходом – до {fmt(max(res5[18][4], res5[18][5]))} млн руб.')
# ================= language, properties
for sl in p.slides:
    for sh in sl.shapes:
        tfs = [c.text_frame for row in sh.table.rows for c in row.cells] if sh.has_table else ([sh.text_frame] if sh.has_text_frame else [])
        for tf in tfs:
            for pa in tf.paragraphs:
                for ru in pa.runs:
                    if ru.text.strip(): ru._r.get_or_add_rPr().set('lang', lang(ru.text))
p.core_properties.author = ''; p.core_properties.last_modified_by = ''
p.save(OUT)
# ================= report: было / стало
for sn, t in ((6, t6), (7, t7)):
    print(f'slide {sn}: Jan-Oct cells changed:', sum(1 for r in KEY for c in range(10) if OLD[(sn, r)][c] != norm(t.cell(r, c + 1).text)))
    for r in KEY:
        o, n = OLD[(sn, r)], [norm(t.cell(r, c).text) for c in range(1, 16)]
        d = [(MO[c][:3], o[c], n[c]) for c in range(10) if o[c] != n[c]]
        if d or o[13:] != n[13:]: print(f'  {norm(t.cell(r, 0).text)[:26]:26} 11М {o[13]} -> {n[13]}, 11+1 {o[14]} -> {n[14]} |', d)
print('slide 3 October:', [(o, norm(t3.cell(r, 7).text)) for r, o in zip(range(1, 11), OLD[(3, 7)])])
print('slide 5 10М:', [(L5[r][:20], OLD[(5, 1)][r], norm(t5.cell(r, 1).text)) for r in (2, 3, 4, 6, 7, 11, 12, 14, 16, 18)])
print('changed cells:', len(log), collections.Counter(s for s, _, _ in log))
print('saved', OUT)
