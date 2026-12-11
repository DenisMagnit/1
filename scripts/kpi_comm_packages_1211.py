"""KPI_Comm 10+2: Instore packages 95 млн on top, for the slides only (user, 11.12: «отдельно сверху ... пока для целей слайдов
только; и в без не РН AdTech, и в с не РН AdTech добавить 95 млн»). Not in the master.

Slides 1, 2 (10M / 10+2) and 6, 7 (by month): new row '   Пакеты' inside Instore digital, after its suppliers / non-suppliers
  (copy of the non-suppliers row): 95 in both columns (without / with non-RN AdTech); BU / target / deviations '-'.
  Instore digital and 'Общая выручка (без М+)' + 95 in both columns; their deviations from BU / target recomputed.
  The split of the total into suppliers / non-suppliers is unchanged (packages are on top, not split).
  Slides 6-7: the 95 sits only in the columns 10М and 10+2 (no month given); month cells of the new row '-'.
Deviations: from the slide values (rounded to 1 млн) - each % is checked to be the same for value ± 0,5.
Usage: python3 -I kpi_comm_packages_1211.py DECK.pptx OUT.pptx
"""
import sys, re, copy
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

IN, OUT = sys.argv[1:3]
PK = 95.0
BU = {1: {'total': 3986.7607713870466, 'instore': 1565.57}, 2: {'total': 5847.318336323806, 'instore': 2508.15}}
TG = {1: {'total': 5809.2 + 932.3}, 2: {'total': 9770.0}}               # targets as on the slides (kpi_comm_stress_1210.py)
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
norm = lambda s: s.replace('\xa0', ' ').strip()
def fmt(v):
    n = int(v + 0.5) if v >= 0 else -int(-v + 0.5)
    t = f'{abs(n):,}'.replace(',', '\xa0'); return ('-' + t) if n < 0 else t
def fpct(x): n = round(x * 100); return '0%' if n == 0 else f'{n:+d}%'
def colour(x):                                                          # deck scheme of 10.12
    n = round(x * 100)
    return 'F4A6A6' if n < -5 else 'A8DBB0' if n > 5 else 'FFD9D9' if n < 0 else 'DDF2DD' if n > 0 else ('FFD9D9' if x < 0 else 'DDF2DD')
num = lambda s: int(norm(s).replace(' ', '').replace('+', ''))
log = []
def put(cell, text, fill=None, sn=None):
    was = norm(cell.text)
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.get_or_add_rPr().set('lang', lang(text))
    if fill:
        pr = cell._tc.find(qn('a:tcPr'))
        old = [e for e in pr if e.tag in (qn('a:noFill'), qn('a:solidFill'))]
        el = etree.Element(qn('a:solidFill')); etree.SubElement(el, qn('a:srgbClr')).set('val', fill)
        if old: old[0].addprevious(el); pr.remove(old[0])
        else: pr.append(el)
    if was != norm(text): log.append((sn, was, norm(text)))
def stable_pct(shown, base):
    """% of (shown value + 95) to base; the same for shown ± 0,5 (the slide value is rounded)."""
    a, b = [fpct((shown + d + PK) / base - 1) for d in (-0.5, 0.5)]
    assert a == b, (shown, base, a, b)
    x = (shown + PK) / base - 1; return fpct(x), colour(x)
def add_row(tbl, after_idx, label):
    trs = tbl.findall(qn('a:tr')); new = copy.deepcopy(trs[after_idx]); trs[after_idx].addnext(new)
    lab = new.findall(qn('a:tc'))[0]
    t = [x for x in lab.iter(qn('a:t')) if x.text and x.text.strip()][0]
    lead = re.match(r'^[\s\xa0]*', t.text).group(0); t.text = lead + label
    return new

p = Presentation(IN)
SL = list(p.slides)
for si in (0, 1):                                                       # slides 1-2
    gf = [sh for sh in SL[si].shapes if sh.has_table][0]; t = gf.table
    labs = [norm(t.cell(r, 0).text) for r in range(len(t.rows))]
    assert labs[2] == 'Общая выручка (без М+)' and labs[8] == 'Instore digital' and labs[9:11] == ['Поставщики', 'Не поставщики'], labs
    for r, key in ((2, 'total'), (8, 'instore')):
        b, w = num(t.cell(r, 1).text), num(t.cell(r, 2).text)
        put(t.cell(r, 1), fmt(b + PK), sn=si + 1); put(t.cell(r, 2), fmt(w + PK), sn=si + 1)
        for c, v in ((6, b), (7, w)):
            txt, f = stable_pct(v, BU[si + 1][key]); put(t.cell(r, c), txt, f, sn=si + 1)
        if key in TG[si + 1]:
            for c, v in ((8, b), (9, w)):
                txt, f = stable_pct(v, TG[si + 1][key]); put(t.cell(r, c), txt, f, sn=si + 1)
    tr = add_row(t._tbl, 10, 'Пакеты')
    t = gf.table
    assert norm(t.cell(11, 0).text) == 'Пакеты'
    for c in range(1, len(t.columns)):
        if c in (1, 2): put(t.cell(11, c), fmt(PK), sn=si + 1)
        elif norm(t.cell(11, c).text): put(t.cell(11, c), '-', sn=si + 1)
    gf.height = sum(r.height for r in t.rows)
t1, t2 = [[sh for sh in SL[i].shapes if sh.has_table][0].table for i in (0, 1)]
for si, col in ((5, 1), (6, 2)):                                        # slides 6-7: 10М / 10+2 from slides 1-2
    gf = [sh for sh in SL[si].shapes if sh.has_table][0]; t = gf.table
    assert [norm(t.cell(1, c).text) for c in (11, 12, 14, 15)] == ['Ноя', 'Дек', '10М', '10+2']
    labs = [norm(t.cell(r, 0).text) for r in range(len(t.rows))]
    assert labs[2] == 'Общая выручка (без М+)' and labs[8] == 'Instore digital', labs
    for r in (2, 8):
        assert num(t.cell(r, 14).text) + PK == num(t1.cell(r, col).text) and num(t.cell(r, 15).text) + PK == num(t2.cell(r, col).text), (si, r)
        put(t.cell(r, 14), norm(t1.cell(r, col).text).replace(' ', '\xa0'), sn=si + 1)
        put(t.cell(r, 15), norm(t2.cell(r, col).text).replace(' ', '\xa0'), sn=si + 1)
    add_row(t._tbl, 10, 'Пакеты'); t = gf.table
    for c in range(1, len(t.columns)):
        if c == 13: continue
        put(t.cell(11, c), fmt(PK) if c in (14, 15) else '-', sn=si + 1)
    gf.height = sum(r.height for r in t.rows)
for s in (SL[0], SL[1], SL[5], SL[6]):                                  # proofing language
    for el in s._element.iter(qn('a:r')):
        tx = el.find(qn('a:t'))
        if tx is not None and (tx.text or '').strip(): el.get_or_add_rPr().set('lang', lang(tx.text))
p.save(OUT)
for x in log: print(x)
