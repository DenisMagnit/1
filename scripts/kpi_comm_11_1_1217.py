"""KPI_Comm 10+2 (1211) -> 11+1 (1217): November = fact of Master_AT_Nov_v5, December operations from 12.17_Сводный.

User, 17.12:
  * November fact from master v5. Sums not on РН AdTech for November will be finalised later: they are taken from the master
    (sheet 'Расшифровка' / risk rows) and every column with them gets the footnote «прогноз, данные на уточнении».
  * December (slides 4-5): no run-rate - December as it is today: СУВД on 17.12 + РР outside СУВД on 16.12 (user, 17.12,
    second round; the run-rate column of slide 4 and its footnote are removed). Fintech in the December column: 0 (nothing
    confirmed in revenue yet); the plan column keeps +37.
  * Commerce expectations for E-com in December (slides 4-5): suppliers 900, non-suppliers 199,2 млн (user, 17.12).
  * Slide 3: November fact against the forecast (FT) and against the preliminary reconciliation of 09.12.
Jan-Oct and the December forecast on slides 1, 2, 6, 7 are not touched (values as on the slides): 11М = 10М + November,
11+1 = 11М + December as shown. Instore packages 95 (July, on top) stay.
Definitions for November (as for Jan-Oct): total rows = master segments ('13 Для слайда') − M+ suppliers; РН E-com,
Instore digital, DMP, Online+DMP = 'Расш_PL (вход)' by 'Признак Ecom по РН' / 'Инвентарь'; non-RN AdTech: total = master
risk segments ('12 Сегменты' 59-67) − risk M+ ('10 PL'), directions = 'Расшифровка' by inventory.
BU 11М = master v5 ('10 PL' BU columns, '13 Для слайда' col F); targets = '2026 Plan AdTech' by month (Mads_Commercial).
Usage: python3 -I kpi_comm_11_1_1217.py DECK_1211.pptx MASTER_v5.xlsx SVOD_1217.xlsx OC_0912.xlsx OUT.pptx
"""
import sys, re, copy, collections, openpyxl
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

DECK, MASTER, SVOD, OC, OUT = sys.argv[1:6]
NOV = 10
PLAN_DEC = {'S': 900.0, 'N': 199.2}                                          # commerce expectations, E-com, December
MO_PL = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']
# commerce targets by month, '2026 Plan AdTech' (Mads_Commercial); year sums = the slide (4 831 / 2 509 / 1 020 / 110 / 926 / 374)
TGM = {'E-com': [170, 180, 325, 193, 280, 420, 455, 380, 445, 475, 648, 860],
       'Digital Instore': [302, 303, 53, 84, 95.5, 111.5, 138.8, 115.4, 150, 280, 300.2, 575.6],
       'Online+DMP': [90, 80, 75, 70, 70, 75, 75, 75, 80, 90, 105, 135],
       'DMP': [7, 7, 8, 8, 7, 6, 6, 6, 8, 10, 11, 26],
       'Внешние рекламодатели': [20, 30, 40, 68.9, 68.3, 63.3, 75.3, 85.1, 98.4, 101.1, 122, 153.7],
       'Монетизаторы e-com': [3, 20, 25, 20, 29, 34, 33, 38, 40, 40, 43.5, 48.5]}
def tg(n):
    s = lambda k: sum(TGM[k][:n])
    S = s('E-com') + s('Digital Instore') + s('Online+DMP') + s('DMP'); N = s('Внешние рекламодатели') + s('Монетизаторы e-com')
    return {('total', 'T'): S + N, ('total', 'S'): S, ('total', 'N'): N, ('ecom', 'S'): s('E-com'), ('instore', 'S'): s('Digital Instore'),
            ('dmp', 'T'): s('DMP'), ('online', 'T'): s('Online+DMP')}
TG10, TG11, TGY = tg(10), tg(11), tg(12)

# ================= master v5
wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
assert wb['13 Для слайда']['B4'].value == 11 and wb['01 Config']['B6'].value == 11
SDR = list(wb['13 Для слайда'].iter_rows(min_row=8, max_row=20, max_col=31, values_only=True))
sd = {str(r[0]).strip(): [x or 0 for x in r[19:31]] for r in SDR}
sdF = {str(r[0]).strip(): r[5] or 0 for r in SDR}                                   # YTD BU, months 1-11
sdB = {str(r[0]).strip(): r[1] or 0 for r in SDR}                                   # BU of month 11
sdN = {str(r[0]).strip(): r[13] or 0 for r in SDR}                                  # BU of the year
SEG = ['Еком/Поставщики/База', 'Еком/Поставщики/Инкремент', 'Еком/Не поставщики/База', 'Еком/Не поставщики/Инкремент',
       'Не еком/Поставщики/База', 'Не еком/Поставщики/Инкремент', 'Не еком/Не поставщики/База', 'Не еком/Не поставщики/Инкремент']
S_, N_, EN = SEG[0:2] + SEG[4:6], SEG[2:4] + SEG[6:8], SEG[2:4]
rev, bu, risk = {}, {}, {}
for r in wb['10 PL'].iter_rows(min_row=4, max_row=95, max_col=36, values_only=True):
    m = lambda a, b: [(x or 0) / 1e6 if isinstance(x, (int, float)) else 0.0 for x in r[a:b]]
    if r[0] == 'Revenue' and r[1] == 'Выручка': rev[r[3]] = m(4, 16); bu[r[3]] = m(24, 36)
    elif r[1] == 'Gross Revenue': rev['Gross'] = m(4, 16); bu['Gross'] = m(24, 36)
    elif r[0] == 'Риск' and r[1] == 'Выручка': risk[r[3]] = m(4, 16)
sg = {r[1]: [x or 0 for x in r[2:14]] for r in wb['12 Сегменты'].iter_rows(min_row=59, max_row=67, max_col=14, values_only=True)}
PLR = [r for r in wb['Расш_PL (вход)'].iter_rows(min_row=2, values_only=True) if isinstance(r[2], (int, float)) and r[3] == 'Ноябрь']
UO = [r for r in wb['Расшифровка'].iter_rows(min_row=12, values_only=True)                  # as the master's risk ('35 ADJ' row 25)
      if isinstance(r[5], (int, float)) and r[2] == 'ноябрь' and r[1] == 'Не РН AdTech, отражено в БиП']
z_ecom = wb['22 Загрузка']['O75'].value / 1e6                                      # E-com by RN, November (= Расш_PL)
pl = lambda f: sum(r[2] for r in PLR if f(r)) / 1e6
uo = lambda f: sum(r[5] for r in UO if f(r)) / 1e6
SUP = lambda r: r[5] == 'Поставщик'; NSUP = lambda r: r[5] == 'Не поставщик'
mp_nov = rev['М+ поставщики'][NOV] + rev['М+ поставщики на РН Еком'][NOV]
NB = {('total', 'S'): sum(sd[k][NOV] for k in S_) - mp_nov, ('total', 'N'): sum(sd[k][NOV] for k in N_),
      ('ecom', 'S'): pl(lambda r: r[6] == 'Ecom' and SUP(r)), ('ecom', 'N'): pl(lambda r: r[6] == 'Ecom' and NSUP(r)),
      ('instore', 'S'): pl(lambda r: r[4] == 'Digital Instore' and SUP(r)), ('instore', 'N'): pl(lambda r: r[4] == 'Digital Instore' and NSUP(r)),
      ('pk', 'T'): 0.0, ('dmp', 'T'): pl(lambda r: r[4] == 'DMP'), ('online', 'T'): pl(lambda r: r[4] == 'Online+DMP'), ('mplus', 'S'): mp_nov}
NR = {('total', 'S'): sum(sg[k][NOV] for k in S_) - risk['М+'][NOV], ('total', 'N'): sum(sg[k][NOV] for k in N_),
      ('ecom', 'S'): uo(lambda r: r[7] == 'E-comm' and r[3] == 'Поставщики'), ('ecom', 'N'): uo(lambda r: r[7] == 'E-comm' and r[3] == 'Не поставщики'),
      ('instore', 'S'): uo(lambda r: r[7] == 'Digital Instore' and r[3] == 'Поставщики'), ('instore', 'N'): uo(lambda r: r[7] == 'Digital Instore' and r[3] == 'Не поставщики'),
      ('pk', 'T'): 0.0, ('dmp', 'T'): uo(lambda r: r[7] == 'DMP'), ('online', 'T'): uo(lambda r: r[7] == 'Online+DMP'), ('mplus', 'S'): risk['М+'][NOV]}
for D in (NB, NR):
    for k in ('total', 'ecom', 'instore'): D[(k, 'T')] = D[(k, 'S')] + D[(k, 'N')]
NW = {k: NB[k] + NR[k] for k in NB}
# checks against the master
assert abs(NB[('total', 'T')] - (rev['Gross'][NOV] - mp_nov)) < 0.01
assert abs(NB[('ecom', 'T')] - z_ecom) < 0.01 and abs(NB[('ecom', 'N')] - sum(sd[k][NOV] for k in EN)) < 0.01
assert abs(NB[('instore', 'T')] - rev['Instore digital'][NOV] - rev['Instore digital на РН Еком'][NOV]) < 0.01
assert abs(NB[('dmp', 'T')] - rev['DMP+ Analitycs'][NOV]) < 0.01
assert abs(NB[('online', 'T')] - rev['DMP+Online'][NOV] - rev['DMP+Online на РН Еком'][NOV]) < 0.01
assert abs(sum(sg[k][NOV] for k in SEG) - sum(v[NOV] for k, v in risk.items())) < 0.01
assert abs(uo(lambda r: True) - sum(v[NOV] for v in risk.values())) < 0.01
mp_ecom = rev['М+ поставщики на РН Еком'][NOV]
fintech = pl(lambda r: r[0] == '1С' and r[4] == 'ФинТех')
# groups by RN for slides 3-4 (E-com without M+ inventory, M+ = all M+ suppliers)
FN = {('all', 'S'): NB[('total', 'S')], ('all', 'N'): NB[('total', 'N')], ('E-com', 'S'): NB[('ecom', 'S')] - mp_ecom, ('E-com', 'N'): NB[('ecom', 'N')]}
FN[('AdTech', 'S')] = FN[('all', 'S')] - FN[('E-com', 'S')]; FN[('AdTech', 'N')] = FN[('all', 'N')] - FN[('E-com', 'N')]; FN[('М+', 'S')] = mp_nov; FN[('М+', 'N')] = 0.0
fn = lambda gs, fs: sum(FN[('all' if gs == ('E-com', 'AdTech') else gs[0], f)] for f in fs)
# BU
bsum = lambda k, n: sum(bu[k][:n])
BU = {}
for n in (10, 11, 12):
    BU[n] = {('total', 'T'): bsum('Gross', n) - bsum('М+ поставщики', n), ('ecom', 'T'): bsum('APP', n), ('instore', 'T'): bsum('Instore digital', n),
             ('dmp', 'T'): bsum('DMP+ Analitycs', n), ('online', 'T'): bsum('DMP+Online', n)}
for n, D in ((10, {k: sdF[k] - sdB[k] for k in SEG}), (11, sdF), (12, sdN)):
    BU[n].update({('total', 'S'): sum(D[k] for k in S_), ('total', 'N'): sum(D[k] for k in N_),
                  ('ecom', 'S'): sum(D[k] for k in SEG[0:2]), ('ecom', 'N'): sum(D[k] for k in EN)})
    BU[n][('ecom', 'T')] = BU[n][('ecom', 'S')] + BU[n][('ecom', 'N')]                # = APP BU except Dec (198,8 vs 191,8 in segments)
assert abs(BU[11][('total', 'S')] + BU[11][('total', 'N')] - BU[11][('total', 'T')]) < 0.05
assert abs(BU[11][('ecom', 'S')] + BU[11][('ecom', 'N')] - BU[11][('ecom', 'T')]) < 0.05

# ================= December: СУВД on 17.12 and РР on 16.12 (12.17_Сводный), as kpi_comm_oc_0912.py (sheet has no week column now)
grp = lambda rn: ('E-com' if str(rn).startswith('E-Commerce') else 'М+' if 'М-плюс' in str(rn) else 'AdTech' if str(rn).startswith('AdTech_') else 'не AdTech')
ws = openpyxl.load_workbook(SVOD, read_only=True, data_only=True)
SU = [r for r in ws['Прогн_Дек'].iter_rows(min_row=4, values_only=True) if r[0] in ('ШС', 'БОНУС') and isinstance(r[5], (int, float))]
assert abs(sum(r[5] for r in SU) / 1e6 - 763.84) < 0.01                                # = pivot 'Общий итог' of the sheet
su_ku = {str(r[4]) for r in SU}
PP = [r for r in ws['PP'].iter_rows(min_row=4, values_only=True) if (r[0] or r[1])]
assert {r[9] for r in PP} == {12}
PPX = [r for r in PP if str(r[15]) not in su_ku]
DV = collections.Counter()
for r in SU:
    assert r[6] in ('Поставщик', 'Не поставщик'), r
    DV[(grp(r[2]), 'N' if r[6] == 'Не поставщик' else 'S', 'СУВД')] += r[5] / 1e6
pp_flag = lambda r: 'N' if r[0] == 'Внешние КА' or (r[0] == 'Сторно' and not r[4]) else 'S'
for r in PPX: DV[(grp(r[16]), pp_flag(r), 'РР')] += (r[11] or 0) / 1e6
assert abs(sum(v for k, v in DV.items() if k[2] == 'РР' and k[0] in ('E-com', 'AdTech')) - 748.52) < 0.02   # = pivot 'РН вне СУВД, но есть в РР'
dv = lambda gs, fs, src: sum(DV[(g, f, src)] for g in gs for f in fs)
# ================= November preliminary reconciliation of 09.12 (12.09_Сводный, 'ПБО_Ноя'), as kpi_comm_oc_0912.py
wo = openpyxl.load_workbook(OC, read_only=True, data_only=True)
PBO = [r for r in wo['ПБО_Ноя'].iter_rows(min_row=3, values_only=True) if isinstance(r[4], (int, float)) and r[3]]
assert abs(sum(r[4] for r in PBO) / 1e6 - 1442.82) < 0.01
PV = collections.Counter()
for r in PBO: PV[(grp(r[7]), 'N' if r[6] == 'Не поставщики' else 'S')] += r[4] / 1e6
pv = lambda gs, fs: sum(PV[(g, f)] for g in gs for f in fs)

# ================= pptx helpers
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda s: s.replace('\xa0', ' ').strip()
def fmt(v, sign=False):
    n = int(v + 0.5) if v >= 0 else -int(-v + 0.5)
    t = f'{abs(n):,}'.replace(',', '\xa0'); t = ('-' + t) if n < 0 else t
    return ('+' + t) if sign and n > 0 else t
def fpct(x): n = round(x * 100); return '0%' if n == 0 else f'{n:+d}%'
def colour(x):                                                                       # deck scheme of 10.12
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
    """Header: main text in the first run's style, the note in the smaller run's style (kept from the cell)."""
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    small = [r for r in runs if r.font.size and r.font.size < runs[0].font.size]
    runs[0].text = main
    keep = [runs[0]]
    if sub is not None:
        assert small, cell.text
        small[0].text = sub; keep.append(small[0])
    for r in runs:
        if all(r is not k for k in keep): r._r.getparent().remove(r._r)
def table(sl): return [sh for sh in sl.shapes if sh.has_table][0].table
def title(sl): return [sh for sh in sl.shapes if sh.name == 'Текст 1'][0]
def set_text(sh, text):
    pr = sh.text_frame.paragraphs[0]
    for r in pr.runs[1:]: r._r.getparent().remove(r._r)
    pr.runs[0].text = text
def regroup(t, row, groups):
    """Header row: split current merges, then merge the given (first, last, text) ranges; formats copied from template cells."""
    tmpl = {c: (copy.deepcopy(t.cell(row, c)._tc.find(qn('a:txBody'))), copy.deepcopy(t.cell(row, c)._tc.find(qn('a:tcPr'))))
            for c in range(len(t.columns)) if not t.cell(row, c).is_spanned}
    for c in range(len(t.columns)):
        cell = t.cell(row, c)
        if cell.is_merge_origin and cell.span_height == 1: cell.split()           # horizontal groups only (row labels span 2 rows)
    for first, last, text, src in groups:
        tc = t.cell(row, first)._tc
        if src is not None:                                                          # style of an old origin cell
            body, pr = tmpl[src]
            tc.replace(tc.find(qn('a:txBody')), copy.deepcopy(body)); tc.replace(tc.find(qn('a:tcPr')), copy.deepcopy(pr))
            tc = t.cell(row, first)._tc
        for c in range(first + 1, last + 1):                                         # clear the cells to be spanned
            for pa in t.cell(row, c).text_frame.paragraphs:
                for r in list(pa.runs): r._r.getparent().remove(r._r)
        if last > first: t.cell(row, first).merge(t.cell(row, last))
        put(t.cell(row, first), text)
def add_note(sl, src_sp, text, name):
    sp = copy.deepcopy(src_sp)
    ids = [int(e.get('id')) for e in sl.shapes._spTree.iter(qn('p:cNvPr'))]
    cnv = sp.find('.//' + qn('p:cNvPr')); cnv.set('id', str(max(ids) + 1)); cnv.set('name', name)
    sl.shapes._spTree.append(sp)
    sh = [s for s in sl.shapes if s.name == name][0]
    set_text(sh, text)
    return sh

p = Presentation(DECK); SL = list(p.slides); assert len(SL) == 7
NOTE = '* Суммы не на РН AdTech за ноябрь — прогноз, данные на уточнении'
note_src = copy.deepcopy([sh for sh in SL[3].shapes if sh.name == 'Сноска ранрейт'][0]._element)
ROWS = {2: ('total', 'T'), 3: ('total', 'S'), 4: ('total', 'N'), 5: ('ecom', 'T'), 6: ('ecom', 'S'), 7: ('ecom', 'N'), 8: ('instore', 'T'),
        9: ('instore', 'S'), 10: ('instore', 'N'), 11: ('pk', 'T'), 12: ('dmp', 'T'), 13: ('online', 'T'), 14: ('mplus', 'S')}
LAB = ['Общая выручка (без М+)', 'Поставщики', 'Не поставщики', 'РН E-com', 'Поставщики', 'Не поставщики', 'Instore digital', 'Поставщики',
       'Не поставщики', 'Пакеты', 'DMP', 'Online+DMP', 'Справочно: М+ поставщики']
t1, t2, t6, t7 = table(SL[0]), table(SL[1]), table(SL[5]), table(SL[6])
for t in (t1, t2, t6, t7): assert [norm(t.cell(r, 0).text) for r in range(2, 15)] == LAB
# 10М (as on the slides) -> 11М, December as on slides 6-7 -> 11+1
V = {}
for r, key in ROWS.items():
    b10, w10 = num(t1.cell(r, 1)), num(t1.cell(r, 2))
    assert (b10, w10) == (num(t6.cell(r, 14)), num(t7.cell(r, 14))), (key, b10, w10)
    db, dw = num(t6.cell(r, 12)), num(t7.cell(r, 12))
    assert (num(t2.cell(r, 1)), num(t2.cell(r, 2))) == (num(t6.cell(r, 15)), num(t7.cell(r, 15)))
    V[key] = {'b11': b10 + NB[key], 'w11': w10 + NW[key], 'by': b10 + NB[key] + db, 'wy': w10 + NW[key] + dw,
              'old_nb': num(t6.cell(r, 11)), 'old_nw': num(t7.cell(r, 11)), 'old_by': num(t2.cell(r, 1)), 'old_wy': num(t2.cell(r, 2))}
# BU and targets on the slides = master / plan file (check of the sources)
for r, key in ROWS.items():
    if norm(t1.cell(r, 3).text) != '-': assert round(BU[10][key]) == num(t1.cell(r, 3)), (key, BU[10][key])
    if norm(t1.cell(r, 4).text) != '-': assert round(TG10[key]) == num(t1.cell(r, 4)), (key, TG10[key])
    if norm(t2.cell(r, 4).text) != '-': assert round(TGY[key]) == num(t2.cell(r, 4)), (key, TGY[key])
    if norm(t2.cell(r, 3).text) != '-' and key in BU[12]: assert round(BU[12][key]) == num(t2.cell(r, 3)), (key, BU[12][key])
# ================= slides 1-2
for sn, t, per, bu_d, tg_d in ((1, t1, '11', BU[11], TG11), (2, t2, '11+1', None, TGY)):
    yr = sn == 2
    hdr(t.cell(0, 0), f'{"11+1" if yr else "11М"} 2026, млн руб.')
    hdr(t.cell(0, 6), f'{"11+1" if yr else "Факт"} vs BU'); hdr(t.cell(0, 8), f'{"11+1" if yr else "Факт"} vs таргет')
    for c in (2, 7, 9): hdr(t.cell(1, c), 'с не РН AdTech*')
    for r, key in ROWS.items():
        b, w = (V[key]['by'], V[key]['wy']) if yr else (V[key]['b11'], V[key]['w11'])
        put(t.cell(r, 1), fmt(b), sn=sn); put(t.cell(r, 2), fmt(w), sn=sn)
        has_bu, has_tg = norm(t.cell(r, 3).text) != '-', norm(t.cell(r, 4).text) != '-'
        if has_bu:
            buv = bu_d[key] if bu_d else num(t.cell(r, 3))
            if bu_d: put(t.cell(r, 3), fmt(buv), sn=sn)
            for c, x in ((6, b / buv - 1), (7, w / buv - 1)): put(t.cell(r, c), fpct(x), colour(x), sn=sn)
        if has_tg:
            tgv = tg_d[key]
            put(t.cell(r, 4), fmt(tgv), sn=sn)
            for c, x in ((8, b / tgv - 1), (9, w / tgv - 1)): put(t.cell(r, c), fpct(x), colour(x), sn=sn)
    set_text(title(SL[sn - 1]), f'Ключевые метрики КПЭ коммерции: {"11+1" if yr else "11М"} 2026')
    add_note(SL[sn - 1], note_src, NOTE, 'Сноска не РН')
# ================= slides 6-7
for sn, t, w in ((6, t6, False), (7, t7, True)):
    for r, key in ROWS.items():
        if key == ('pk', 'T'): continue                                              # packages: months '-', totals unchanged (95)
        put(t.cell(r, 11), fmt(NW[key] if w else NB[key]), sn=sn)
        put(t.cell(r, 14), fmt(V[key]['w11' if w else 'b11']), sn=sn); put(t.cell(r, 15), fmt(V[key]['wy' if w else 'by']), sn=sn)
    assert num(t.cell(11, 14)) == 95 == num(t.cell(11, 15))
    regroup(t, 0, [(1, 11, 'Факт', None), (12, 12, 'Прогноз', 11), (14, 15, 'Итого', 14)])
    put(t.cell(1, 14), '11М'); put(t.cell(1, 15), '11+1')
    if w:
        put(t.cell(1, 11), 'Ноя*')
        add_note(SL[sn - 1], note_src, NOTE + '; входят в 11М и 11+1', 'Сноска не РН')
# ================= slide 3: November, fact against the forecast and the reconciliation of 09.12
s3 = SL[2]; t3 = table(s3)
R4 = {1: (('E-com', 'AdTech'), 'SN'), 2: (('E-com', 'AdTech'), 'S'), 3: (('E-com', 'AdTech'), 'N'), 4: (('E-com',), 'SN'), 5: (('E-com',), 'S'),
      6: (('E-com',), 'N'), 7: (('AdTech',), 'SN'), 8: (('AdTech',), 'S'), 9: (('AdTech',), 'N'), 10: (('М+',), 'SN')}
assert [norm(t3.cell(r, 0).text) for r in range(11)] == ['Ноябрь 2026, млн руб.', 'Общая выручка (без М+)', 'Поставщики', 'Не поставщики', 'E-com',
                                                           'Поставщики', 'Не поставщики', 'Не E-com', 'Поставщики', 'Не поставщики', 'Справочно: М+ (вне общей выручки)']
res3 = {}
for r, (gs, fs) in R4.items():
    fc, pre, fa = num(t3.cell(r, 1)), pv(gs, fs), fn(gs, fs)
    assert round(pre) == num(t3.cell(r, 4)), (r, pre, t3.cell(r, 4).text)          # the reconciliation of 09.12 as on the slide
    put(t3.cell(r, 2), fmt(pre), sn=3); put(t3.cell(r, 3), fmt(fa - pre, sign=True), sn=3); put(t3.cell(r, 4), fmt(fa), sn=3)
    put(t3.cell(r, 5), f'{round(fa / fc * 100)}%', sn=3); put(t3.cell(r, 6), fmt(fa - fc, sign=True), sn=3)
    res3[r] = (fc, pre, fa)
hdr(t3.cell(0, 2), 'Предв. сверка на 09.12')
hdr(t3.cell(0, 3), 'Разница со сверкой')
hdr(t3.cell(0, 4), 'Факт ', '(мастер, вкл 1С)')
tot3 = res3[1]
set_text(title(s3), f'Ноябрь. Факт = {fmt(tot3[2])} млн руб. = {round(tot3[2] / tot3[0] * 100)}% прогноза')
set_text([sh for sh in s3.shapes if sh.name == 'TextBox 327'][0], 'Факт ноября против прогноза и предв. сверки на 09.12')
# ================= slide 4: December, СУВД on 17.12 + РР on 16.12
s4 = SL[3]; t4 = table(s4)
assert [norm(t4.cell(r, 0).text) for r in range(1, 11)] == [norm(t3.cell(r, 0).text) for r in range(1, 11)]
assert norm(t4.cell(0, 5).text).startswith('Ранрейт на полный декабрь')
# run-rate column removed; its width goes evenly to the other data columns (table width unchanged)
grid = t4._tbl.tblGrid; gcols = grid.findall(qn('a:gridCol')); w5 = int(gcols[5].get('w')); grid.remove(gcols[5])
rest = [g for i, g in enumerate(gcols) if i not in (0, 5)]
for i, g in enumerate(rest): g.set('w', str(int(g.get('w')) + w5 // len(rest) + (w5 % len(rest) if i == len(rest) - 1 else 0)))
for tr in t4._tbl.findall(qn('a:tr')): tr.remove(tr.findall(qn('a:tc'))[5])
t4 = table(s4)
assert [norm(t4.cell(0, c).text) for c in (5, 7, 10)] == ['% от прогноза (ранрейт)', 'План коммерции (E-com)', 'Справочно: ноябрь по сверке (искл М+ и ФинТех)']
for sh in [sh for sh in s4.shapes if sh.name == 'Сноска ранрейт']: sh._element.getparent().remove(sh._element)
PL4 = {4: PLAN_DEC['S'] + PLAN_DEC['N'], 5: PLAN_DEC['S'], 6: PLAN_DEC['N']}
res4 = {}
for r, (gs, fs) in R4.items():
    fc, su, rr_ = num(t4.cell(r, 1)), dv(gs, fs, 'СУВД'), dv(gs, fs, 'РР')
    tot = su + rr_
    put(t4.cell(r, 2), fmt(su), sn=4); put(t4.cell(r, 3), fmt(rr_), sn=4); put(t4.cell(r, 4), fmt(tot), sn=4)
    put(t4.cell(r, 5), f'{round(tot / fc * 100)}%', sn=4); put(t4.cell(r, 6), fmt(tot - fc, sign=True), sn=4)
    assert (norm(t4.cell(r, 7).text) != '-') == (r in PL4), r
    if r in PL4:
        pl_ = PL4[r]
        put(t4.cell(r, 7), fmt(pl_), sn=4); put(t4.cell(r, 8), fpct(tot / pl_ - 1), sn=4); put(t4.cell(r, 9), fmt(tot - pl_, sign=True), sn=4)
    put(t4.cell(r, 10), fmt(fn(gs, fs)), sn=4)
    res4[r] = (fc, su, rr_, tot, PL4.get(r))
hdr(t4.cell(0, 2), 'СУВД на 17.12'); hdr(t4.cell(0, 3), 'РР вне СУВД на 16.12')
hdr(t4.cell(0, 5), '% от прогноза'); hdr(t4.cell(0, 6), 'Откл. от прогноза')
hdr(t4.cell(0, 8), 'Откл. от плана, %'); hdr(t4.cell(0, 9), 'Откл. от плана, млн')
hdr(t4.cell(0, 10), 'Справочно: ноябрь, факт ', '(мастер, вкл 1С)')
tot4 = res4[1]
set_text(title(s4), f'Декабрь. В СУВД и РР на 17.12 = {fmt(tot4[3])} млн руб. = {round(tot4[3] / tot4[0] * 100)}% прогноза')
set_text([sh for sh in s4.shapes if sh.name == 'TextBox 327'][0], 'СУВД на 17.12 и реестр РР вне СУВД на 16.12 против прогноза')
# ================= slide 5: E-com 11+1
s5 = SL[4]; t5 = table(s5)
L5 = [norm(t5.cell(r, 0).text) for r in range(15)]
assert L5[2:5] == ['E-com: основной КПЭ (без М+ и финтех)', 'Поставщики', 'Не поставщики'] and L5[6] == '+ М+ поставщики (РН E-com)'
assert L5[7] == 'E-com с М+' and L5[11] == '+ Финтех подтверждённый в выручке' and L5[12] == 'E-com с М+ и финтехом'
e_s, e_n = FN[('E-com', 'S')], FN[('E-com', 'N')]
d_s, d_n = dv(('E-com',), 'S', 'СУВД') + dv(('E-com',), 'S', 'РР'), dv(('E-com',), 'N', 'СУВД') + dv(('E-com',), 'N', 'РР')
assert abs(d_s + d_n - res4[4][3]) < 1e-9
ft_dec = num(t5.cell(11, 4)); assert ft_dec == num(t5.cell(11, 3)) == 37                  # fintech in the plan column: kept
NOV5 = {3: e_s, 4: e_n, 6: mp_ecom, 8: e_s + mp_ecom, 9: e_n, 11: fintech, 13: e_s + mp_ecom, 14: e_n + fintech}
DEC5 = {3: d_s, 4: d_n, 6: 0.0, 8: d_s, 9: d_n, 11: 0.0, 13: d_s, 14: d_n}                       # as it is on 17.12
PLN5 = {3: PLAN_DEC['S'], 4: PLAN_DEC['N'], 6: 0.0, 8: PLAN_DEC['S'], 9: PLAN_DEC['N'], 11: ft_dec, 13: PLAN_DEC['S'], 14: PLAN_DEC['N'] + ft_dec}
for tr, (a, b) in {2: (3, 4), 7: (8, 9), 12: (13, 14)}.items():
    NOV5[tr] = NOV5[a] + NOV5[b]; DEC5[tr] = DEC5[a] + DEC5[b]; PLN5[tr] = PLN5[a] + PLN5[b]
res5 = {}
for r in NOV5:
    sign = r in (6, 11)
    b10, dpl = num(t5.cell(r, 1)), PLN5[r]
    y_rr, y_pl = b10 + NOV5[r] + DEC5[r], b10 + NOV5[r] + dpl
    put(t5.cell(r, 2), fmt(NOV5[r], sign), sn=5); put(t5.cell(r, 3), fmt(DEC5[r], sign) if (DEC5[r] or not sign) else '0', sn=5)
    put(t5.cell(r, 4), fmt(dpl, sign) if (dpl or not sign) else '0', sn=5)
    put(t5.cell(r, 5), fmt(y_rr, sign), sn=5); put(t5.cell(r, 6), fmt(y_pl, sign), sn=5)
    if norm(t5.cell(r, 8).text) != '-':
        tgt = num(t5.cell(r, 8))
        for c, x in ((9, y_rr / tgt - 1), (10, y_pl / tgt - 1)): put(t5.cell(r, c), fpct(x), colour(x), sn=5)
    res5[r] = (b10, NOV5[r], DEC5[r], dpl, y_rr, y_pl)
hdr(t5.cell(0, 0), '11+1 2026, млн руб.')
regroup(t5, 0, [(1, 2, 'Факт', 1), (3, 4, 'Декабрь', 2), (5, 6, 'Факт + декабрь', 5), (9, 10, '11+1 vs таргет', 9)])
for c, txt in ((2, 'Ноя, факт'), (3, 'Дек, СУВД + РР на 17.12'), (4, 'Дек, план коммерции'), (5, '11+1, дек на 17.12'), (6, '11+1, дек план'),
               (9, 'дек на 17.12'), (10, 'дек план')): hdr(t5.cell(1, c), txt)
set_text(title(s5), f'E-com 11+1: КПЭ {fmt(res5[2][4])} млн с декабрём на 17.12, {fmt(res5[2][5])} млн – по плану коммерции; '
                    f'с М+ и финтехом – до {fmt(max(res5[12][4], res5[12][5]))} млн руб.')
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
# ================= report
f1 = lambda x: f'{x:,.1f}'.replace(',', ' ')
print('November (base / non-RN / with):')
for k in NB: print(f'  {str(k):24} {f1(NB[k]):>9} {f1(NR[k]):>8} {f1(NW[k]):>9}')
print('BU 11М', {k: round(v, 1) for k, v in BU[11].items()}); print('Targets 11М', {k: round(v, 1) for k, v in TG11.items()})
print('FinTech Nov', round(fintech, 2), 'M+ e-com Nov', round(mp_ecom, 2))
print('slide 3 (fc, prelim, fact):', {r: tuple(round(x, 1) for x in v) for r, v in res3.items()})
print('slide 4 (fc, СУВД, РР, total, plan):', {r: tuple(None if x is None else round(x, 1) for x in v) for r, v in res4.items()})
print('slide 5 (10М, Nov, Dec 17.12, Dec plan, 11+1 17.12, 11+1 plan):', {r: tuple(round(x, 1) for x in v) for r, v in res5.items()})
print('changed cells:', len(log), collections.Counter(s for s, _, _ in log))
print('saved', OUT)
