"""AdTech_DMP_to_Instore: upside slide (RTO uplift on FE stores, RA on-top via Magnit Market, non-suppliers already in base)."""
import sys, os, re, copy
from lxml import etree
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from slide_dup import dup_slide
from pptx import Presentation
from pptx.util import Emu
from pptx.oxml.ns import qn
SRC, OUT = sys.argv[1:3]
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
E = 914400
# ---------------- numbers
DF = [0.881, 0.752, 0.627, 0.522, 0.436, 0.391]          # implied discount factors of the deck (Appendix 3)
MONTHS = [5.818, 12, 12, 12, 12, 3]                      # FE screens working, month-equivalents: electricity line of '21 ФЭ_мес' (Jun 23%, Jul 58%, Aug 2027 – Mar 2032 100%)
TAX = 0.25
MM, SALES, UPL, GM = 428, 9e6, 0.006, 0.235              # e-mail: +0.6% RTO, 9 mn sales / MM / month, gross margin 23.5%
rto_m = MM * SALES * UPL; mar_m = rto_m * GM
npv_fe = sum(mar_m * m * (1 - TAX) * d for m, d in zip(MONTHS, DF)) / 1e6
MONTHS_D = [3.545, 12, 12, 12, 12, 2]                    # DSB banners working: electricity line of '20 ДШБ_мес' (Aug 5%, Sep 50%, Oct 2027 – Feb 2032 100%)
MM_D, UPL_D = 550, 0.0042                                # e-mail: DSB on MM +0.42% RTO
rto_d = MM_D * SALES * UPL_D; mar_d = rto_d * GM
npv_dsb = sum(mar_d * m * (1 - TAX) * d for m, d in zip(MONTHS_D, DF)) / 1e6
npv1 = npv_fe + npv_dsb
rto_tot = rto_m * sum(MONTHS) + rto_d * sum(MONTHS_D); mar_tot = rto_tot * GM
REV = [49.1, 302.6, 417.6, 479.8, 558.1, 118.9]          # project revenue by year (Appendix 3)
SHARE = 329.065053 / 2123.0                              # RA outside KU / DI revenue, 10M 2026 (screenshot)
CK = 155.1 / 582.4                                       # СК payouts / base budgets 2026 (СК model)
ra = sum(REV) * SHARE; ra_net = ra * (1 - CK)
npv2 = sum(r * SHARE * (1 - CK) * (1 - TAX) * d for r, d in zip(REV, DF))
NS = [6.8, 26.8, 46.8, 66.8, 86.8, 106.8 * 3 / 12]        # non-supplier income in the model (slide 4: 6.8 in 2027, +20 a year; end Mar 2032) = FE 214.5 + DSB 46.2
NPV3 = sum(n * (1 - TAX) * d for n, d in zip(NS, DF))     # share of base NPV 135.5 (video cameras 25.9 are non-KU but not non-suppliers)
TOTAL = round(npv1) + round(npv2)                        # display total = sum of displayed components
f0 = lambda v: f'{v:,.0f}'.replace(',', ' ')
f1 = lambda v: f'{v:,.1f}'.replace(',', ' ').replace('.', ',')
print('fe %.1f dsb %.1f rto %.0f mar %.0f mar/yr %.1f' % (npv_fe, npv_dsb, rto_tot / 1e6, mar_tot / 1e6, (mar_m + mar_d) * 12 / 1e6))
print('npv1 %.1f npv2 %.1f total %.1f ra %.1f net %.1f share %.4f ck %.4f ns %.1f npv3 %.1f' % (npv1, npv2, TOTAL, ra, ra_net, SHARE, CK, sum(NS), NPV3))
# ---------------- helpers
def lang(t): return 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
def run(t, sz, b=False, col='000000'):
    for a in (' млн', ' млрд', ' тыс.', ' руб.', ' мес.', ' г.'): t = t.replace(a, '\u00a0' + a[1:])
    return (f'<a:r><a:rPr lang="{lang(t)}" sz="{sz}" b="{int(b)}" dirty="0"><a:solidFill><a:srgbClr val="{col}"/></a:solidFill></a:rPr>'
            f'<a:t xml:space="preserve">{t}</a:t></a:r>')
def para(runs, algn='l', bullet=False, spc=0):
    sp = f'<a:spcBef><a:spcPts val="{spc}"/></a:spcBef>' if spc else ''
    bu = ('<a:buFont typeface="Arial"/><a:buChar char="•"/>' if bullet else '<a:buNone/>')
    ind = ' marL="171450" indent="-171450"' if bullet else ''
    return f'<a:p><a:pPr algn="{algn}"{ind}>{sp}{bu}</a:pPr>{"".join(runs)}</a:p>'
def shape(sid, name, x, y, w, h, paras, line=None, fill=None, anchor='t', ins=(152400, 127000), geom='roundRect', dash=False):
    dsh = '<a:prstDash val="dash"/>' if dash else ''
    ln = f'<a:ln w="12700"><a:solidFill><a:srgbClr val="{line}"/></a:solidFill>{dsh}</a:ln>' if line else '<a:ln><a:noFill/></a:ln>'
    fl = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else '<a:noFill/>'
    av = '<a:avLst><a:gd name="adj" fmla="val 6000"/></a:avLst>' if geom == 'roundRect' else '<a:avLst/>'
    xml = (f'<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="{A}">'
           f'<p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
           f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="{geom}">{av}</a:prstGeom>{fl}{ln}</p:spPr>'
           f'<p:txBody><a:bodyPr wrap="square" lIns="{ins[0]}" tIns="{ins[1]}" rIns="{ins[0]}" bIns="{ins[1]}" rtlCol="0" anchor="{anchor}"><a:noAutofit/></a:bodyPr>'
           f'<a:lstStyle/>{"".join(paras)}</p:txBody></p:sp>')
    return etree.fromstring(xml)
# ---------------- slide
p = Presentation(SRC)
src = p.slides[7]                                        # appendix slide without charts (same layout)
assert not any(x.has_chart for x in src.shapes)
s = dup_slide(p, src)
lst = p.slides._sldIdLst; items = list(lst)
new = [e for e in items if p.part.related_part(e.get(qn('r:id'))) is s.part][0]
lst.remove(new); lst.insert(4, new)                      # right after slide 4
keep = []
for sh in list(s.shapes):
    if sh.is_placeholder or sh.name == 'Подзаголовок': continue
    if sh.has_chart:                                     # drop chart and its relationship
        rid = sh._element.find('.//' + qn('c:chart')).get(qn('r:id')); s.part.drop_rel(rid)
    sh._element.getparent().remove(sh._element)
ph = {x.placeholder_format.idx: x for x in s.placeholders}
def set_text(shp, text):
    pr = shp.text_frame.paragraphs[0]
    for r in pr.runs[1:]: r._r.getparent().remove(r._r)
    pr.runs[0].text = text; pr.runs[0]._r.find(qn('a:rPr')).set('lang', 'ru-RU')
set_text(ph[10], f'Upside сверх модели: ещё +{f0(TOTAL)} млн NPV от роста РТО и on-top РА')
set_text([x for x in s.shapes if x.name == 'Подзаголовок'][0], 'Эффекты проектов Instore, которые не вошли в базовый NPV +135,5 млн, и вклад непоставщиков, который в нём уже есть')
tb = ph[17].text_frame._txBody
for p_ in tb.findall(qn('a:p')): tb.remove(p_)
for line in ['NPV – после налога 25%, WACC 20%. РТО: пилоты ФЭ и ДШБ на ММ 2024 г., по графику запуска в модели; продажи и маржа ММ – коммерческий контроллинг. РА: доля вне КУ в выручке DI 10М 2026; СК – средняя по базе СК 2026. Непоставщики – слайд 4']:
    tb.append(etree.fromstring(f'<a:p xmlns:a="{A}"><a:r><a:rPr lang="ru-RU" dirty="0"/><a:t xml:space="preserve">{line}</a:t></a:r></a:p>'))
tree = s.shapes._spTree
sid = max(int(e.get('id')) for e in s._element.iter(qn('p:cNvPr'))) + 1
X = [365760, 4252807, 8139853]; W = 3683847
RED, GREY, DG = 'FF452C', '595959', 'BFBFBF'
cards = [
    ('1. Рост РТО магазинов с ФЭ и ДШБ', f'+{f0(npv1)}', ' млн', f'NPV · ФЭ +{f0(npv_fe)} млн, ДШБ +{f0(npv_dsb)} млн', RED, RED),
    ('2. On-top РА через Магнит Маркет', f'+{f0(npv2)}', ' млн', f'NPV · +{f0(ra)} млн выручки за 2027–2032', RED, RED),
    ('3. Доходы от непоставщиков', f'≈{f0(NPV3)}', ' млн', 'NPV · уже в базе 135,5 млн', GREY, DG),
]
for i, (lab, v, u, sub, col, line) in enumerate(cards):
    tree.append(shape(sid, f'Upside KPI {i+1}', X[i], int(1.19 * E), W, int(1.18 * E), [
        para([run(lab, 1400, False, col)], 'ctr'),
        para([run(v, 3000, True, col), run(u, 1800, True, col)], 'ctr', spc=200),
        para([run(sub, 1200, False, GREY)], 'ctr', spc=200)], line=line, anchor='ctr', ins=(76200, 50800))); sid += 1
bul = lambda t: para([run(t, 1200, False, '404040')], bullet=True, spc=400)
hdr = lambda t, c: para([run(t, 1200, True, c)])
texts = [
    [hdr('Как считали', RED),
     bul('Пилоты 2024 г. на ММ: ФЭ +0,6% РТО магазина (согласован с финконтроллингом), ДШБ +0,42%'),
     bul(f'Продажи ММ 9 млн в месяц, валовая маржа 23,5%: +{f1(mar_m / MM / 1e3)} тыс. руб. (ФЭ) и +{f1(mar_d / MM_D / 1e3)} тыс. руб. (ДШБ) на ММ в месяц'),
     bul(f'428 ММ с ФЭ и 550 ММ с ДШБ по графику запуска в модели: +{f1(rto_tot / 1e9)} млрд РТО и +{f0(mar_tot / 1e6)} млн валовой маржи'),
     bul('Эффект для сети: в PL AdTech не попадает')],
    [hdr('Как считали', RED),
     bul('За 10М 2026 РА вне КУ принесли Digital Instore 329 млн из 2 123 млн выручки – 15,5%'),
     bul(f'Ту же долю применяем к выручке проектов: +{f0(ra)} млн за 2027–2032'),
     bul(f'За вычетом СК агентствам (~27%): +{f0(ra_net)} млн к EBITDA'),
     bul('Деньги РА идут через Магнит Маркет, в базовой модели их нет')],
    [hdr('Уже в модели', GREY),
     bul('Доход непоставщиков: 6,8 млн в 2027 г. и +20 млн в год'),
     bul(f'Всего {f0(sum(NS))} млн за 2027–2032: ФЭ 215 млн, ДШБ 46 млн'),
     bul(f'Это около {f0(NPV3)} млн из базового NPV 135,5 млн ({NPV3 / 135.5:.0%}): главный драйвер эффекта'),
     bul('Факт Digital Instore за 10М 2026: непоставщики – 137 млн')],
]
for i, ps in enumerate(texts):
    tree.append(shape(sid, f'Upside method {i+1}', X[i], int(2.52 * E), W, int(2.75 * E), ps, fill='F2F2F2')); sid += 1
tot = f'Итого сверх модели: +{f0(TOTAL)} млн NPV – больше базового эффекта 135,5 млн'
tree.append(shape(sid, 'Upside total', 365760, int(5.47 * E), 11457940, int(0.48 * E),
                  [para([run(tot, 1400, True, '000000')])], line=RED, anchor='ctr', ins=(152400, 45720)))
# ---------------- executive summary (slide 2): upside block at the top of the right column, margin chart below it
ex = p.slides[1]; et = ex.shapes._spTree
esid = max(int(e.get('id')) for e in ex._element.iter(qn('p:cNvPr'))) + 1
nm = lambda n: [x for x in ex.shapes if x.name == n]
mh = nm('Заголовок маржи')[0]; RX, RW = mh.left, mh.width             # right column
Y_H = mh.top                                                           # section headers row (2.53")
et.append(shape(esid, 'Upside заголовок', RX, Y_H, RW, mh.height, [para([
    run('Upside сверх модели: ', 1600, True, '000000'), run(f'+{f0(TOTAL)} млн NPV', 1600, True, RED),
    run('   подробнее – слайд 5', 1200, False, GREY)])], geom='rect', ins=(0, 0))); esid += 1
GAP = int(0.15 * E); TW = (RW - GAP) // 2; TY = int(2.88 * E); TH = int(0.58 * E); NUMW = int(1.38 * E)
tiles = [(f'+{f0(npv1)}', ['Рост РТО магазинов', 'с ФЭ и ДШБ']), (f'+{f0(npv2)}', ['On-top РА через', 'Магнит Маркет'])]
for k, (v, lab) in enumerate(tiles):
    x = RX + k * (TW + GAP)
    et.append(shape(esid, f'Upside плитка {k+1}', x, TY, TW, TH, [para([run(v, 2200, True, RED), run(' млн', 1400, True, RED)])],
                    line=RED, anchor='ctr', ins=(137160, 0), dash=True)); esid += 1
    et.append(shape(esid, f'Upside подпись {k+1}', x + NUMW, TY, TW - NUMW - int(0.08 * E), TH, [para([run(l_, 1100, False, GREY)]) for l_ in lab],
                    anchor='ctr', ins=(0, 0), geom='rect')); esid += 1
# margin block moves down; chart keeps its width and axis line, bars get shorter
Y_M = int(3.60 * E); mh.top = Y_M
ch = nm('График маржи')[0]; PB = ch.top + ch.height * (0.14 + 0.70)  # axis line (unchanged, group labels stay)
vals = list(ch.chart.plots[0].series[0].values)
OFF, TIP, LBL = int(0.402 * E), 228600, int(0.125 * E)                # data label above bar, arrow tip, delta label above bracket
top85 = Y_M + mh.height + int(0.05 * E) + LBL + TIP + OFF             # tallest bar top so that the delta label clears the header
HP = (PB - top85) / (max(v for v in vals if v) / 100)                 # plot height for axis 0..100
new_top = Y_M + mh.height; bottom = ch.top + ch.height
ch.top = int(new_top); ch.height = int(bottom - new_top)
ml = ch.chart._chartSpace.find('.//' + qn('c:plotArea') + '/' + qn('c:layout') + '/' + qn('c:manualLayout'))
ml.find(qn('c:y')).set('val', f'{(PB - HP - new_top) / ch.height:.4f}'); ml.find(qn('c:h')).set('val', f'{HP / ch.height:.4f}')
bar = lambda v: PB - HP * v / 100
pairs = [(vals[0], vals[1]), (vals[3], vals[4])]                       # DMP -> Instore for EBITDA and Net Profit margins
for arr, lbl, (vd, vi) in zip(nm('Стрелка маржи'), nm('Разница маржи'), pairs):
    top = int(bar(vi) - OFF - TIP); h = int(bar(vd) - OFF - top)
    arr.top = top; arr.height = h
    pth = arr._element.find('.//' + qn('a:path')); pth.set('h', str(h)); pth.find(qn('a:moveTo') + '/' + qn('a:pt')).set('y', str(h))
    lbl.top = top - LBL
# spelling language on the new slide
for r in s._element.iter(qn('a:r')):
    t_ = r.find(qn('a:t')); rp = r.find(qn('a:rPr'))
    if t_ is not None and rp is not None and (t_.text or '').strip(): rp.set('lang', lang(t_.text))
p.save(OUT)
print('saved', OUT, len(p.slides))
