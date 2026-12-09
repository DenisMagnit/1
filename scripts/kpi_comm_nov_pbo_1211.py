"""KPI_Comm (user's version): November by the preliminary bonus report + income outside БиП; December run-rate × 1,15.

Slides 2, 6, 7 (slide 1 is 10M - no November): November instead of the Stress-master forecast =
  preliminary bonus report (12.09_Сводный, 'ПБО_Ноя', РН AdTech) + income outside БиП (1С: М+, ФинТех, Digital Instore,
  services) - master forecast for November ('35 ADJ по сегментам', 'Прогноз 1С', 50,7), all non-suppliers, not E-com.
  Rows: total (without M+), РН E-com (by РН from the report), 'Справочно: М+ поставщики' (РН М-плюс from the report);
  Instore / DMP / Online cannot be split from the report (no inventory) - forecast kept. Non-RN AdTech - master forecast.
Slide 4: run-rate for full December × 1,15 (entries speed up towards the month end), short footnote.
Usage: python3 -I kpi_comm_nov_pbo_1211.py DECK.pptx oc_0912.xlsx STRESS.xlsx OUT.pptx
"""
import sys, re, copy, collections, openpyxl
from lxml import etree
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

DECK, OC, MASTER, OUT = sys.argv[1:5]
NOV, DEC = 10, 11
K_RR = 1.15
grp = lambda rn: ('E-com' if str(rn).startswith('E-Commerce') else 'М+' if 'М-плюс' in str(rn) else 'AdTech' if str(rn).startswith('AdTech_') else 'не AdTech')
# ---------------- November: preliminary bonus report
wb = openpyxl.load_workbook(OC, read_only=True, data_only=True)
PBO = [r for r in wb['ПБО_Ноя'].iter_rows(min_row=3, values_only=True) if isinstance(r[4], (int, float)) and r[3]]
assert abs(sum(r[4] for r in PBO) / 1e6 - 1442.82) < 0.01
NV = collections.Counter()
for r in PBO: NV[(grp(r[7]), 'N' if r[6] == 'Не поставщики' else 'S')] += r[4] / 1e6
# December entered on 09.12 (for the run-rate), as kpi_comm_rr_1210.py
SU = [r for r in wb['Прогн_Дек'].iter_rows(min_row=4, values_only=True) if r[1] in ('ШС', 'БОНУС') and isinstance(r[6], (int, float))]
su_ku = {str(r[5]) for r in SU}
PPX = [r for r in wb['PP'].iter_rows(min_row=4, values_only=True) if (r[0] or r[1]) and str(r[15]) not in su_ku]
DV = collections.Counter()
for r in SU: DV[(grp(r[3]), 'N' if r[7] == 'Не поставщик' else 'S')] += r[6] / 1e6
pp_flag = lambda r: 'N' if r[0] == 'Внешние КА' or (r[0] == 'Сторно' and not r[4]) else 'S'
for r in PPX: DV[(grp(r[16]), pp_flag(r))] += (r[11] or 0) / 1e6
# ---------------- Stress master
wm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
rev, risk = {}, {}
for r in wm['10 PL'].iter_rows(min_row=4, max_row=90, max_col=16, values_only=True):
    v = [(x or 0) / 1e6 if isinstance(x, (int, float)) else 0.0 for x in r[4:16]]
    if r[0] == 'Revenue' and r[1] == 'Выручка': rev[r[3]] = v
    elif r[0] == 'Риск' and r[1] == 'Выручка': risk[r[3]] = v
sd = {r[0]: [x or 0 for x in r[19:31]] for r in wm['13 Для слайда'].iter_rows(min_row=8, max_row=21, max_col=31, values_only=True)}
sg = {r[1]: [x or 0 for x in r[2:14]] for r in wm['12 Сегменты'].iter_rows(min_row=59, max_row=67, max_col=14, values_only=True)}
adj = {r[1]: r[4:16] for r in wm['35 ADJ по сегментам'].iter_rows(min_row=1, max_row=20, max_col=16, values_only=True) if r[1]}
C1 = [k for k in adj if str(k).startswith('Прогноз 1С')][0]
ONE_C = adj[C1][NOV]                                                  # income outside БиП, November forecast, млн
assert abs(ONE_C - 50.70) < 0.01, ONE_C
SEG = ['Еком/Поставщики/База', 'Еком/Поставщики/Инкремент', 'Еком/Не поставщики/База', 'Еком/Не поставщики/Инкремент',
       'Не еком/Поставщики/База', 'Не еком/Поставщики/Инкремент', 'Не еком/Не поставщики/База', 'Не еком/Не поставщики/Инкремент']
S_, N_ = SEG[0:2] + SEG[4:6], SEG[2:4] + SEG[6:8]
s = lambda D, ks, m: sum(D[k][m] for k in ks)
B = {('total', 'S'): [s(sd, S_, m) - rev['М+ поставщики'][m] for m in range(12)], ('total', 'N'): [s(sd, N_, m) for m in range(12)],
     ('ecom', 'N'): [None] * 10 + [s(sd, SEG[2:4], m) for m in (NOV, DEC)], ('mplus', 'S'): rev['М+ поставщики'][:]}
B[('ecom', 'S')] = [None] * 10 + [rev['APP'][m] - B[('ecom', 'N')][m] for m in (NOV, DEC)]
R = {('total', 'S'): [s(sg, S_, m) - risk['М+'][m] for m in range(12)], ('total', 'N'): [s(sg, N_, m) for m in range(12)],
     ('ecom', 'S'): risk['APP'][:], ('ecom', 'N'): [0.0] * 12, ('mplus', 'S'): risk['М+'][:]}
E10 = {'S': 3316.37, 'N': 566.06}                                     # РН E-com 10M from the revenue export (slide 1)
NEWNOV = {('total', 'S'): NV[('E-com', 'S')] + NV[('AdTech', 'S')], ('total', 'N'): NV[('E-com', 'N')] + NV[('AdTech', 'N')] + ONE_C,
          ('ecom', 'S'): NV[('E-com', 'S')], ('ecom', 'N'): NV[('E-com', 'N')], ('mplus', 'S'): NV[('М+', 'S')] + NV[('М+', 'N')]}
assert not NV[('не AdTech', 'S')] and not NV[('не AdTech', 'N')]
def calc(nov_new):
    out = {}
    for k in ('total', 'ecom', 'mplus'):
        for g in ('S', 'N') if k != 'mplus' else ('S',):
            b = B[(k, g)][:]
            if nov_new: b[NOV] = NEWNOV[(k, g)]
            b10 = E10[g] if k == 'ecom' else sum(b[:10])
            yr = b10 + b[NOV] + b[DEC]; r = R[(k, g)]
            out[(k, g)] = {'b10': b10, 'yr': yr, 'wyr': yr + sum(r), 'nov': b[NOV], 'wnov': b[NOV] + r[NOV]}
    for k in ('total', 'ecom'):
        out[(k, 'T')] = {x: out[(k, 'S')][x] + out[(k, 'N')][x] for x in out[(k, 'S')]}
    return out
OLD, NEW = calc(False), calc(True)

lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda x: x.replace(' ', ' ').strip()
def fmt(v, sign=False, nb=False):
    n = int(v + 0.5) if v >= 0 else -int(-v + 0.5)
    t = f'{abs(n):,}'.replace(',', ' ' if nb else ' '); t = ('-' + t) if n < 0 else t
    return ('+' + t) if sign and n > 0 else t
def fpct(x): n = round(x * 100); return '0%' if n == 0 else f'{n:+d}%'
def colour(x):
    n = round(x * 100)
    return 'F4A6A6' if n < -5 else 'A8DBB0' if n > 5 else 'FFD9D9' if n < 0 else 'DDF2DD' if n > 0 else ('FFD9D9' if x < 0 else 'DDF2DD')
num_ = lambda c: int(norm(c.text).replace(' ', '').replace('+', ''))
close = lambda c, v: abs(num_(c) - v) <= 0.51
log = []
def put(cell, text, fill=None, sn=None):
    was = norm(cell.text)
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.get_or_add_rPr().set('lang', lang(text))
    if fill:
        f = cell._tc.find(qn('a:tcPr')).find(qn('a:solidFill')); f[0].set('val', fill)
    if was != norm(text): log.append((sn, was, norm(text)))
table = lambda sl: [sh for sh in sl.shapes if sh.has_table][0].table

p = Presentation(DECK); SL = list(p.slides); assert len(SL) == 7
ROWS = [(('total', 'T'), 'Общая выручка (без М+)'), (('total', 'S'), 'Поставщики'), (('total', 'N'), 'Не поставщики'),
        (('ecom', 'T'), 'РН E-com'), (('ecom', 'S'), 'Поставщики'), (('ecom', 'N'), 'Не поставщики')]
MROW = 13
# ================= slide 2
t2 = table(SL[1]); assert norm(t2.cell(0, 0).text) == '10+2 2026, млн руб.' and norm(t2.cell(MROW, 0).text) == 'Справочно: М+ поставщики'
TGY = {('total', 'T'): 9770.0, ('total', 'S'): 8470.0, ('total', 'N'): 1300.0, ('ecom', 'S'): 4831.0}
for i, (key, lab) in enumerate(ROWS + [(('mplus', 'S'), 'Справочно: М+ поставщики')]):
    r = 2 + i if i < 6 else MROW
    assert norm(t2.cell(r, 0).text) == lab
    o, n = OLD[key], NEW[key]
    assert close(t2.cell(r, 1), o['yr']) and close(t2.cell(r, 2), o['wyr']), (lab, t2.cell(r, 1).text, o['yr'], t2.cell(r, 2).text, o['wyr'])
    put(t2.cell(r, 1), fmt(n['yr']), sn=2); put(t2.cell(r, 2), fmt(n['wyr']), sn=2)
    if key[0] == 'mplus': continue
    bu = num_(t2.cell(r, 3))                                          # BU year as shown (exact: '13 Для слайда', col N)
    bux = {('total', 'T'): 5847.32, ('total', 'S'): 4847.27, ('total', 'N'): 1000.05, ('ecom', 'T'): 1733.90, ('ecom', 'S'): 983.97, ('ecom', 'N'): 749.93}[key]
    assert round(bux) == bu
    cols = [(6, n['yr'] / bux - 1), (7, n['wyr'] / bux - 1)]
    if key in TGY: cols += [(8, n['yr'] / TGY[key] - 1), (9, n['wyr'] / TGY[key] - 1)]
    for c, x in cols: put(t2.cell(r, c), fpct(x), colour(x), sn=2)
# ================= slides 6-7: November column, 10+2
for si, w in ((5, False), (6, True)):
    t = table(SL[si]); assert norm(t.cell(1, 11).text) == 'Ноя' and norm(t.cell(MROW, 0).text) == 'Справочно: М+ поставщики'
    for i, (key, lab) in enumerate(ROWS + [(('mplus', 'S'), 'Справочно: М+ поставщики')]):
        r = 2 + i if i < 6 else MROW
        o, n = OLD[key], NEW[key]; x = 'wnov' if w else 'nov'
        assert close(t.cell(r, 11), o[x]), (si + 1, lab, t.cell(r, 11).text, o[x])
        put(t.cell(r, 11), fmt(n[x]), sn=si + 1)
        put(t.cell(r, 15), norm(t2.cell(r, 2 if w else 1).text), sn=si + 1)
    if norm(t.cell(0, 11).text) == 'Прогноз': put(t.cell(0, 11), 'Предв. / прогноз', sn=si + 1)
# ================= slide 4: run-rate × 1,15 + footnote
s4 = SL[3]; gf4 = [sh for sh in s4.shapes if sh.has_table][0]; t4 = gf4.table
assert norm(t4.cell(0, 5).text).startswith('Ранрейт на полный декабрь')
R4 = {1: (('E-com', 'AdTech'), 'SN'), 2: (('E-com', 'AdTech'), 'S'), 3: (('E-com', 'AdTech'), 'N'), 4: (('E-com',), 'SN'), 5: (('E-com',), 'S'),
      6: (('E-com',), 'N'), 7: (('AdTech',), 'SN'), 8: (('AdTech',), 'S'), 9: (('AdTech',), 'N'), 10: (('М+',), 'SN')}
res4 = {}
for r, (gs, fs) in R4.items():
    fa = sum(DV[(g, f)] for g in gs for f in fs); rr_old = fa * 31 / 9; rr = rr_old * K_RR
    assert close(t4.cell(r, 5), rr_old), (r, t4.cell(r, 5).text, rr_old)
    res4[r] = (fa, rr)
# forecast given to FT, December (kpi_comm_rr_1210.py: FT file for E-com, master vF_upd for the rest), 0.01
FCX = {1: 1795.07, 2: 1472.66, 3: 322.41, 4: 1197.88, 5: 938.43, 6: 259.45, 7: 597.19, 8: 534.23, 9: 62.96, 10: 213.85}
for r, (fa, rr) in res4.items():
    fc = FCX[r]; assert close(t4.cell(r, 1), fc), (r, t4.cell(r, 1).text, fc)
    put(t4.cell(r, 5), fmt(rr, nb=True), sn=4); put(t4.cell(r, 6), f'{round(rr / fc * 100)}%', sn=4)
    d = rr - fc; put(t4.cell(r, 7), ('+' if d >= 0.5 else '') + fmt(d, nb=True), sn=4)
hr = [x for pp in t4.cell(0, 5).text_frame.paragraphs for x in pp.runs]
assert hr[0].text == 'Ранрейт на полный декабрь '
hr[0].text = 'Ранрейт на полный декабрь* '
bottom = gf4.top + sum(int(tr.get('h')) for tr in t4._tbl.findall(qn('a:tr')))
tb = s4.shapes.add_textbox(gf4.left, Emu(max(bottom, gf4.top + gf4.height) + 60000), gf4.width, Emu(260000)); tb.name = 'Сноска ранрейт'
tf = tb.text_frame; tf.word_wrap = True
for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'): setattr(tf, m, 0)
run = tf.paragraphs[0].add_run()
run.text = '* Ранрейт = заведённое на 01–09.12 × 31/9 × 1,15: к концу месяца заведение доходов ускоряется'
run.font.size = Pt(10); run.font.color.rgb = RGBColor(0x59, 0x59, 0x59); run._r.get_or_add_rPr().set('lang', 'ru-RU')
for sl in SL:
    for sh in sl.shapes:
        tfs = [c.text_frame for r_ in sh.table.rows for c in r_.cells] if sh.has_table else ([sh.text_frame] if sh.has_text_frame else [])
        for tf_ in tfs:
            for pa in tf_.paragraphs:
                for rn in pa.runs:
                    if rn.text.strip(): rn._r.get_or_add_rPr().set('lang', lang(rn.text))
p.save(OUT)
for x in log: print(x)
print('November new (млн):', {f'{k[0]}_{k[1]}': round(v, 2) for k, v in NEWNOV.items()}, '| 1С', round(ONE_C, 2))
for k in NEW: print(k, 'old Nov', round(OLD[k]['nov'], 2), 'new Nov', round(NEW[k]['nov'], 2), '| 10+2 old', round(OLD[k]['yr'], 2), 'new', round(NEW[k]['yr'], 2), round(NEW[k]['wyr'], 2))
for r, (fa, rr) in res4.items(): print('slide 4 row', r, round(fa, 2), '-> run-rate', round(rr, 2), f'{rr / FCX[r]:.0%}')
print('saved', OUT)
