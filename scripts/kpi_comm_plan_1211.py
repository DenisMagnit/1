"""KPI_Comm 10+2 (user's version of 11.12): commerce plan for December E-com (user, 11.12: suppliers 866, non-suppliers 175 млн).

Slide 4 (December operational): 3 new columns after 'Отклонение (ранрейт)': 'План коммерции' (E-com rows only, the rest '-'),
  deviation of the run-rate from the plan in % (RR / plan - 1) and in млн (RR - plan). Table font 14 -> 12 pt to fit 12 columns.
Slide 5 (E-com steps): new December variant 'Дек, план коммерции' (KPI = plan; M+ and fintech add-ons as in the run-rate
  variant: M+ 0, fintech 37), its 10+2 and deviation from the FT target; the user's split rows under 'E-com с М+' and
  'E-com с М+ и финтехом' filled by the user's pattern (M+ -> suppliers, fintech -> non-suppliers) for every column.
Usage: python3 -I kpi_comm_plan_1211.py DECK.pptx OUT.pptx
"""
import sys, re, copy
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

IN, OUT = sys.argv[1:3]
PLAN = {'S': 866.0, 'N': 175.0}                                        # commerce plan, December E-com (user, 11.12)
K, RRD = 1.15, 31 / 9
DEC_FACT = {1: 376.50, 2: 341.97, 3: 34.54, 4: 191.52, 5: 183.69, 6: 7.83, 7: 184.98, 8: 158.27, 9: 26.71, 10: 22.55}  # kpi_comm_oc_0912.py
FO = (25.24 + 32.27 + 54.18) / 3                                       # fintech forecast per month (as in the deck)
TG = {'T': 6100.0, 'S': 4885.34986, 'N': 1036.737862}                 # FT targets 2026 (as on slide 5)

lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda s: s.replace('\xa0', ' ').strip()
def fmt(v, sign=False):
    n = int(v + 0.5) if v >= 0 else -int(-v + 0.5)
    t = f'{abs(n):,}'.replace(',', '\xa0'); t = ('-' + t) if n < 0 else t
    return ('+' + t) if sign and n > 0 else t
def fpct(x): n = round(x * 100); return '0%' if n == 0 else f'{n:+d}%'
def colour(x):                                                         # deck scheme of 10.12
    n = round(x * 100)
    return 'F4A6A6' if n < -5 else 'A8DBB0' if n > 5 else 'FFD9D9' if n < 0 else 'DDF2DD' if n > 0 else ('FFD9D9' if x < 0 else 'DDF2DD')
log = []
def runs_of(tc): return tc.findall('.//' + qn('a:r'))
def set_text(tc, text, src_run=None, sn=None):
    """Text into a cell: first run kept (or a copy of src_run when the cell has none); other runs removed."""
    was = ''.join(t.text or '' for t in tc.iter(qn('a:t')))
    rs = runs_of(tc)
    p_ = tc.find('.//' + qn('a:p'))
    if not rs:
        r = copy.deepcopy(src_run); end = p_.find(qn('a:endParaRPr'))
        (end.addprevious(r) if end is not None else p_.append(r)); rs = [r]
    for r in rs[1:]: r.getparent().remove(r)
    for extra in tc.findall('.//' + qn('a:p'))[1:]: extra.getparent().remove(extra)
    rs[0].find(qn('a:t')).text = text
    rp = rs[0].find(qn('a:rPr'))
    if rp is None: rp = etree.SubElement(rs[0], qn('a:rPr')); rs[0].insert(0, rp)
    rp.set('lang', lang(text))
    if norm(was) != norm(text): log.append((sn, norm(was), text))
def set_two(tc, main, sub, sn=None):
    """Header in the deck's two sizes: bold main run + small run (copied from the cell's own small run, or made from main)."""
    rs = runs_of(tc)
    small = [r for r in rs if r.find(qn('a:rPr')) is not None and r.find(qn('a:rPr')).get('b') == '0']
    main_r = [r for r in rs if r not in small][0]
    sm = copy.deepcopy(small[0]) if small else None
    set_text(tc, main, sn=sn)
    if sub:
        if sm is None:
            sm = copy.deepcopy(main_r); rp = sm.find(qn('a:rPr')); rp.set('b', '0'); rp.set('sz', str(int(int(rp.get('sz')) * 0.75)))
        sm.find(qn('a:t')).text = sub; sm.find(qn('a:rPr')).set('lang', lang(sub)); main_r.addnext(sm)
def fill(tc, val):
    pr = tc.find(qn('a:tcPr'))
    old = [e for e in pr if e.tag in (qn('a:noFill'), qn('a:solidFill'))]
    el = etree.Element(qn('a:solidFill')); etree.SubElement(el, qn('a:srgbClr')).set('val', val)
    if old: old[0].addprevious(el); pr.remove(old[0])
    else:
        ext = pr.find(qn('a:extLst')); (ext.addprevious(el) if ext is not None else pr.append(el))
def clear_fill(tc):
    pr = tc.find(qn('a:tcPr'))
    for e in [e for e in pr if e.tag == qn('a:solidFill')]: pr.remove(e)
def tcs(tr): return tr.findall(qn('a:tc'))
def clone_col(tbl, after, hmerge_row0=False, wcol=None):
    """Copy column `after` (index in every row) and insert it right after; returns the new grid column."""
    g = tbl.find(qn('a:tblGrid')).findall(qn('a:gridCol'))
    ng = copy.deepcopy(g[after]); g[after].addnext(ng)
    ext = ng.find(qn('a:extLst'))
    if ext is not None: ng.remove(ext)                                 # colId must stay unique
    for i, tr in enumerate(tbl.findall(qn('a:tr'))):
        c = tcs(tr)[after]; nc = copy.deepcopy(c)
        for a in ('gridSpan', 'rowSpan'):
            if a in nc.attrib: del nc.attrib[a]
        c.addnext(nc)
    return ng
def span(tc, n):
    tc.set('gridSpan', str(n))
def as_hmerge(tc):
    tc.set('hMerge', '1')
    for a in ('gridSpan', 'rowSpan'):
        if a in tc.attrib: del tc.attrib[a]
    for r in runs_of(tc): r.getparent().remove(r)
def cell_text(tc): return ''.join(t.text or '' for t in tc.iter(qn('a:t'))).strip()
def set_sizes(tbl, big_from, big_to, small_from, small_to):
    for el in tbl.iter(qn('a:rPr'), qn('a:endParaRPr')):
        s = el.get('sz')
        if s == big_from: el.set('sz', big_to)
        elif s == small_from: el.set('sz', small_to)

p = Presentation(IN)
SL = list(p.slides)
# ======================= slide 4: commerce plan for E-com, deviations of the run-rate from it
gf4 = [sh for sh in SL[3].shapes if sh.has_table][0]; tbl4 = gf4.table._tbl
H4 = [cell_text(c) for c in tcs(tbl4.findall(qn('a:tr'))[0])]
H4 = [norm(x) for x in H4]
assert len(H4) == 9 and H4[5].startswith('Ранрейт на полный декабрь') and H4[7] == 'Отклонение (ранрейт)' and H4[8].startswith('Справочно: ноябрь'), H4
rows4 = tbl4.findall(qn('a:tr'))
RR = {r: DEC_FACT[r] * RRD * K for r in DEC_FACT}
for r in range(1, 11):                                                 # the slide shows these run-rates
    assert abs(int(cell_text(tcs(rows4[r])[5]).replace(' ', '').replace('\xa0', '')) - RR[r]) <= 0.51, (r, cell_text(tcs(rows4[r])[5]), RR[r])
for _ in range(3): clone_col(tbl4, 7)                                  # 3 copies of 'Отклонение (ранрейт)' -> cols 8, 9, 10
rows4 = tbl4.findall(qn('a:tr'))
h = tcs(rows4[0])
set_two(h[8], 'План коммерции ', '(E-com)', sn=4)
set_two(h[9], 'Откл. от плана, % ', '(ранрейт)', sn=4)
set_two(h[10], 'Откл. от плана, млн ', '(ранрейт)', sn=4)
PL4 = {4: PLAN['S'] + PLAN['N'], 5: PLAN['S'], 6: PLAN['N']}
for r in range(1, 11):
    c = tcs(rows4[r])
    if r in PL4:
        pl, rr = PL4[r], RR[r]
        set_text(c[8], fmt(pl), sn=4); set_text(c[9], fpct(rr / pl - 1), sn=4); set_text(c[10], fmt(rr - pl, sign=True), sn=4)
    else:
        for k in (8, 9, 10): set_text(c[k], '-', sn=4)
set_sizes(tbl4, '1400', '1200', '1050', '900')
for el in rows4[0].iter(qn('a:rPr'), qn('a:endParaRPr')):              # header: 10 / 8 pt, narrower margins
    el.set('sz', '1000' if el.get('sz') == '1200' else '800' if el.get('sz') == '900' else el.get('sz'))
for tc in tcs(rows4[0])[1:]:
    pr = tc.find(qn('a:tcPr')); pr.set('marL', '36576'); pr.set('marR', '36576')
set_two(tcs(rows4[0])[7], 'Откл. ', '(ранрейт)', sn=4)                 # was 'Отклонение (ранрейт)': the word broke in the narrow column
W4 = [2250000] + [836855] * 10 + [0]
W4[-1] = gf4.width - sum(W4)
for g, w in zip(tbl4.find(qn('a:tblGrid')).findall(qn('a:gridCol')), W4): g.set('w', str(w))
for tr in rows4[1:]: tr.set('h', '320040')
# ======================= slide 5: December by the commerce plan + split rows
gf5 = [sh for sh in SL[4].shapes if sh.has_table][0]; tbl5 = gf5.table._tbl
rows5 = tbl5.findall(qn('a:tr'))
LAB = {2: 'E-com: основной КПЭ (без М+ и финтех)', 3: 'Поставщики', 4: 'Не поставщики', 6: '+ М+ поставщики (РН E-com)', 7: 'E-com с М+',
       8: 'Поставщики', 9: 'Не поставщики', 11: '+ Финтех подтверждённый в выручке', 12: 'E-com с М+ и финтехом', 13: 'Поставщики', 14: 'Не поставщики'}
assert {r: norm(cell_text(tcs(rows5[r])[0])) for r in LAB} == LAB
assert [norm(cell_text(c)) for c in tcs(rows5[1])] == ['', '10М', 'Ноя, предв. 09.12', 'Дек, ранрейт по 01-09.12 × 1,15', '10+2', '', '2026', '10+2 vs таргет']
assert norm(cell_text(tcs(rows5[8])[1])).replace(' ', '') == '3254+62' and cell_text(tcs(rows5[14])[1]) == '566+132'     # the user's pattern
# numbers: columns 10M, Nov, Dec RR, Dec plan
RRS, RRN = 183.69 * RRD * K, 7.83 * RRD * K
KS = [3316.37 - 62.40, 587.54 - 5.90, RRS, PLAN['S']]
KN = [566.06, 61.65, RRN, PLAN['N']]
MP = [62.40, 5.90, 0.0, 0.0]
FT_ = [131.90, FO, FO, FO]
V = {'KS': KS, 'KN': KN, 'mp': MP, 'fo': FT_}
V['K'] = [a + b for a, b in zip(KS, KN)]
V['c1S'] = [a + b for a, b in zip(KS, MP)]; V['c1N'] = KN; V['c1'] = [a + b for a, b in zip(V['K'], MP)]
V['c2S'] = V['c1S']; V['c2N'] = [a + b for a, b in zip(KN, FT_)]; V['c2'] = [a + b for a, b in zip(V['c1'], FT_)]
def yr(k, var):                                                        # 10+2: 10M + Nov + Dec(variant 2 = RR, 3 = plan)
    a = V[k]; return a[0] + a[1] + a[var]
R5 = {2: ('K', 'T'), 3: ('KS', 'S'), 4: ('KN', 'N'), 6: ('mp', None), 7: ('c1', 'T'), 8: ('c1S', 'S'), 9: ('c1N', 'N'),
      11: ('fo', None), 12: ('c2', 'T'), 13: ('c2S', 'S'), 14: ('c2N', 'N')}
for r, (k, _) in R5.items():                                           # current deck values reproduced (RR variant)
    if r in (8, 9, 13, 14): continue
    add = k in ('mp', 'fo')
    assert [norm(cell_text(c)) for c in tcs(rows5[r])[1:5]] == [norm(x) for x in (fmt(V[k][0], add), fmt(V[k][1], add), fmt(V[k][2], add) if round(V[k][2]) else '0', fmt(yr(k, 2), add))], (r, k, [cell_text(c) for c in tcs(rows5[r])[1:5]])
# columns: clone Dec RR (3) -> 4; 10+2 (now 5) -> 6; deviation (now 9) -> 10
clone_col(tbl5, 3); clone_col(tbl5, 5); clone_col(tbl5, 9)
rows5 = tbl5.findall(qn('a:tr'))
h0 = tcs(rows5[0])                                                     # [label, Факт, Предв(span), hM, hM*, Ф+П, Ф+П*, spacer, Таргет, Откл, Откл*]
span(h0[2], 3); as_hmerge(h0[4]); span(h0[5], 2); as_hmerge(h0[6]); span(h0[9], 2); as_hmerge(h0[10])
h1 = tcs(rows5[1])
set_text(h1[4], 'Дек, план коммерции', sn=5)
set_text(h1[5], '10+2, дек ранрейт', sn=5); set_text(h1[6], '10+2, дек план', sn=5)
set_text(h0[9], '10+2 vs таргет', sn=5)
set_text(h1[9], 'дек ранрейт', sn=5); set_text(h1[10], 'дек план', sn=5)
src_num = runs_of(tcs(rows5[3])[1])[0]                                  # regular number run (row 'Поставщики')
for r, (k, g) in R5.items():
    c = tcs(rows5[r]); add = k in ('mp', 'fo')
    vals = [V[k][0], V[k][1], V[k][2], V[k][3], yr(k, 2), yr(k, 3)]
    for ci, v in zip((1, 2, 3, 4, 5, 6), vals):
        set_text(c[ci], fmt(v, add) if round(v) else '0', src_run=src_num, sn=5)
    if g is None: continue
    set_text(c[8], fmt(TG[g]), src_run=src_num, sn=5)
    for ci, var in ((9, 2), (10, 3)):
        x = yr(k, var) / TG[g] - 1
        set_text(c[ci], fpct(x), src_run=src_num, sn=5); fill(c[ci], colour(x))
W5 = [2900000, 936401, 936401, 936401, 936401, 936401, 936401, 134452, 936401, 936401, 0]
W5[-1] = gf5.width - sum(W5)
for gcol, w in zip(tbl5.find(qn('a:tblGrid')).findall(qn('a:gridCol')), W5): gcol.set('w', str(w))
for i, tr in enumerate(rows5):                                         # 3 more rows of header text: tighter rows
    tr.set('h', '330000' if i < 2 else '137160' if i in (5, 10) else '310896')
# title
tp = [sh for sh in SL[4].shapes if sh.is_placeholder and sh.has_text_frame and len(sh.text_frame.text) > 5][0].text_frame.paragraphs[0]
for r_ in tp.runs[1:]: r_._r.getparent().remove(r_._r)
tp.runs[0].text = (f'E-com 10+2: КПЭ {fmt(yr("K", 2))} млн с декабрём по ранрейту, {fmt(yr("K", 3))} млн – по плану коммерции; '
                   f'с М+ и финтехом – до {fmt(yr("c2", 3))} млн руб.')
tp.runs[0]._r.get_or_add_rPr().set('lang', 'ru-RU')
# proofing language for every run of the two slides
for s in (SL[3], SL[4]):
    for el in s._element.iter(qn('a:r')):
        t = el.find(qn('a:t'))
        if t is not None and (t.text or '').strip(): el.get_or_add_rPr().set('lang', lang(t.text))
p.save(OUT)
for x in log: print(x)
print('slide 5 10+2 RR / plan:', {k: (round(yr(k, 2), 1), round(yr(k, 3), 1)) for k, _ in R5.values()})
