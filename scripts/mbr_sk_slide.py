"""MBR AdTech (Oct 2026): new slide with the base and the super-commission (СК) of advertising agencies (РА) for 2026.

Source (priority): reconciled table 'Премии_РА_2026_свод_обороты__премии.xlsx', sheet 'Премии_расчет':
  per agency x month: 'Выручка за месяц' (agency turnover) and 'Начисление за месяц' (СК accrued by period of turnover;
  the quarterly cumulative scale re-rates the quarter, so a month's accrual = quarter-to-date premium - previous month's).
Working document 'ДС_СК_-_агентства' (secondary): sheet 'Сводная' - payout budget 2026; sheet 'Калькулятор' - the scale
  (used only in the slide's comments).
Totals only (no agency / client detail):
  'Оборот РА' = all agency turnover in the calculation; 'База СК' = the same without the CPA line (the file itself says CPA must
  not count for СК: no premium on it); 'СК' = accrual; 'Ставка СК' = СК / База СК.
December = forecast: turnover and base = average of October-November (Q4 run-rate), СК = base x Q4 rate to date
  (Oct-Nov СК / base). What is already entered for December in the file (preliminary) is inside the forecast.
Usage: python3 -I mbr_sk_slide.py MBR.pptx SVOD.xlsx WORK.xlsx OUT.pptx
"""
import sys, re, copy, openpyxl
from collections import defaultdict
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_LINE
from pptx.dml.color import RGBColor
from pptx.util import Emu, Pt
from pptx.oxml.ns import qn

MBR, SVOD, WORK, OUT = sys.argv[1:5]
num = lambda x: x if isinstance(x, (int, float)) else 0.0
# ------------------------------------------------------------------ data
ws = openpyxl.load_workbook(SVOD, data_only=True)['Премии_расчет']
hdr = [c.value for c in ws[1]]
assert hdr[:12] == ['Наименование РА', 'Квартал', 'Месяц №', 'Месяц', 'Выручка за месяц', 'Выручка накоп. с начала кв.',
                    'Уник. клиентов с начала кв.', 'Ставка по объему', 'Бонус за клиентов', 'Ставка, %', 'Премия накоп. с начала кв.',
                    'Начисление за месяц'], hdr
rows = [r for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]
is_cpa = lambda name: re.search(r'(СРА|CPA)\s*$', name.strip()) is not None
cpa_names = {r[0] for r in rows if is_cpa(r[0])}
assert len(cpa_names) == 1, cpa_names
assert all(num(r[11]) == 0 for r in rows if r[0] in cpa_names), 'CPA line has СК'
T, C, S = defaultdict(float), defaultdict(float), defaultdict(float)          # turnover, CPA turnover, СК; by month, руб
act, earn = defaultdict(set), defaultdict(set)                               # agencies with base / with СК, by quarter
for r in rows:
    m, q = int(r[2]), int(r[1])
    assert q == (m - 1) // 3 + 1
    T[m] += num(r[4]); S[m] += num(r[11])
    if r[0] in cpa_names: C[m] += num(r[4]); continue
    if num(r[4]): act[q].add(r[0])
    if num(r[11]): earn[q].add(r[0])
mln = lambda d: {k: v / 1e6 for k, v in d.items()}
T, C, S = mln(T), mln(C), mln(S)
B = {m: T[m] - C[m] for m in range(1, 13)}
dec_in = {'T': T[12], 'B': B[12], 'S': S[12]}                                 # already entered for December (preliminary)
rate_q4 = (S[10] + S[11]) / (B[10] + B[11])
T[12] = (T[10] + T[11]) / 2; C[12] = (C[10] + C[11]) / 2; B[12] = T[12] - C[12]; S[12] = B[12] * rate_q4
assert T[12] >= dec_in['T'] and S[12] >= dec_in['S'], (T[12], dec_in)
Q = {q: {k: sum(D[m] for m in range(3 * q - 2, 3 * q + 1)) for k, D in (('T', T), ('B', B), ('S', S), ('C', C))} for q in (1, 2, 3, 4)}
Y = {k: sum(Q[q][k] for q in Q) for k in ('T', 'B', 'S', 'C')}
wk = openpyxl.load_workbook(WORK, data_only=True)['Сводная']
assert str(wk['A1'].value).strip() == 'Бюджет на выплаты'
BUDGET = wk['A3'].value / 1e6
print('months (turnover / base / СК):', [(m, round(T[m], 1), round(B[m], 1), round(S[m], 2)) for m in range(1, 13)])
print('quarters:', {q: {k: round(v, 2) for k, v in Q[q].items()} for q in Q}, 'year:', {k: round(v, 2) for k, v in Y.items()})
print('Q4 rate', round(rate_q4 * 100, 2), '| Dec entered', {k: round(v, 2) for k, v in dec_in.items()}, '| budget', BUDGET)
print('agencies with base / with СК by quarter:', {q: (len(act[q]), len(earn[q])) for q in (1, 2, 3, 4)})

# ------------------------------------------------------------------ helpers
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
def fmt(v): n = int(v + 0.5) if v >= 0 else -int(-v + 0.5); return f'{n:,}'.replace(',', '\xa0')
pct = lambda x: f'{x * 100:.0f}%'
def strip_ids(el):
    for ext in el.iter(qn('a:ext')):
        if ext.find('{http://schemas.microsoft.com/office/drawing/2014/main}creationId') is not None: ext.getparent().remove(ext)
    for ext in list(el.iter(qn('p:ext'))):
        if ext.get('uri') == '{D42A27DB-BD31-4B8C-83A1-F6EECF244321}': ext.getparent().remove(ext)
    for lst in list(el.iter(qn('a:extLst'), qn('p:extLst'))):
        if len(lst) == 0: lst.getparent().remove(lst)
    return el
def set_runs(parent, text, b=None, i=None):
    """First run of the paragraph(s) under parent gets the text; other runs removed."""
    rs = parent.findall('.//' + qn('a:r'))
    rs[0].find(qn('a:t')).text = text
    for r in rs[1:]: r.getparent().remove(r)
    rp = rs[0].find(qn('a:rPr')); rp.set('lang', lang(text))
    if b is not None: rp.set('b', '1' if b else '0')
    if i is not None: rp.set('i', '1' if i else '0')
def set_fill(tc, scheme_lum95=True):
    pr = tc.find(qn('a:tcPr'))
    for e in [e for e in pr if e.tag in (qn('a:noFill'), qn('a:solidFill'))]: pr.remove(e)
    f = etree.SubElement(pr, qn('a:solidFill')); sc = etree.SubElement(f, qn('a:schemeClr')); sc.set('val', 'bg1')
    etree.SubElement(sc, qn('a:lumMod')).set('val', '95000')
    ext = pr.find(qn('a:extLst'))
    if ext is not None: ext.addprevious(f)
def xfrm(el, x=None, y=None, cx=None, cy=None):
    xf = el.find('.//' + qn('a:xfrm')) if el.find('.//' + qn('a:xfrm')) is not None else el.find('.//' + qn('p:xfrm'))
    off, ext = xf.find(qn('a:off')), xf.find(qn('a:ext'))
    if x is not None: off.set('x', str(x))
    if y is not None: off.set('y', str(y))
    if cx is not None: ext.set('cx', str(cx))
    if cy is not None: ext.set('cy', str(cy))

# ------------------------------------------------------------------ slide
prs = Presentation(MBR)
src = prs.slides[6]
assert src.shapes.title is None or True
by_name = {sh.name: sh for sh in src.shapes}
need = ['Текст 1', 'Номер слайда 2', 'Google Shape;326;p48', 'Chart title', 'TextBox 25', 'Rounded Rectangle 4']
assert all(n in by_name for n in need), [n for n in need if n not in by_name]
s = prs.slides.add_slide(src.slide_layout)
tree = s.shapes._spTree
for sh in list(s.shapes): tree.remove(sh._element)
el = {n: strip_ids(copy.deepcopy(by_name[n]._element)) for n in need}
for n in need: tree.append(el[n])
L, TOP, W, RX, RW = 457200, 603504, 5440676, 6355080, 5440680
# title and slide number
set_runs(el['Текст 1'], f'Супер-комиссия РА 2026: {fmt(Y["S"])} млн руб., {pct(Y["S"] / Y["B"])} от базы СК')
fld = el['Номер слайда 2'].find('.//' + qn('a:fld')); fld.find(qn('a:t')).text = str(len(prs.slides))
# table
gf = el['Google Shape;326;p48']; tbl = gf.find('.//' + qn('a:tbl'))
trs = tbl.findall(qn('a:tr'))
assert len(trs) == 11 and len(tbl.find(qn('a:tblGrid'))) == 6
t_hdr, t_first, t_norm, t_total = trs[0], trs[1], trs[2], trs[10]
for tr in trs[1:]: tbl.remove(tr)
for tc, text in zip(t_hdr.findall(qn('a:tc')), ['Супер-комиссия, млн руб.', 'Оборот РА', 'База СК', None, 'СК', 'Ставка СК']):
    if text is not None: set_runs(tc, text)
MON = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь (прогноз)']
def add_row(tpl, label, t, b, sk, bold=None, italic=None, fill=False):
    tr = copy.deepcopy(tpl)
    tcs = tr.findall(qn('a:tc'))
    for tc, text in zip(tcs, [label, fmt(t), fmt(b), None, fmt(sk), pct(sk / b) if b else '-']):
        if text is None: continue
        set_runs(tc, text, b=bold, i=italic)
        if fill: set_fill(tc)
    tbl.append(tr)
first = True
for q in (1, 2, 3, 4):
    for m in range(3 * q - 2, 3 * q + 1):
        add_row(t_first if first else t_norm, MON[m - 1], T[m], B[m], S[m], bold=False, italic=(m == 12)); first = False
    add_row(t_norm, f'Q{q}', Q[q]['T'], Q[q]['B'], Q[q]['S'], bold=True, fill=True)
add_row(t_total, '2026', Y['T'], Y['B'], Y['S'], bold=True)
n_rows = len(tbl.findall(qn('a:tr'))); RH = 182880
for tr in tbl.findall(qn('a:tr')): tr.set('h', str(RH))
xfrm(gf, x=L, y=TOP, cx=W, cy=n_rows * RH)
gf.find('.//' + qn('p:cNvPr')).set('name', 'SK by month')
# note box under the table: December forecast
nb = el['Rounded Rectangle 4']
note = (f'* Декабрь — прогноз: оборот и база СК = среднее за октябрь–ноябрь, СК — по ставке Q4 ({pct(rate_q4)}). '
        f'На текущую дату по декабрю заведено: база {fmt(dec_in["B"])} млн руб., СК {fmt(dec_in["S"])} млн руб.')
set_runs(nb, note)
xfrm(nb, x=L, y=TOP + n_rows * RH + 228600, cx=W, cy=632460)
nb.find('.//' + qn('p:cNvPr')).set('name', 'December forecast note')
# chart title + native chart
ct = el['Chart title']; set_runs(ct, 'База СК и начисленная СК по месяцам, млн руб.'); xfrm(ct, x=RX, y=TOP - 45720, cx=RW)
cd = CategoryChartData()
cd.categories = ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя', 'Дек*']
cd.add_series('База СК', [round(B[m], 1) for m in range(1, 13)])
cd.add_series('СК', [round(S[m], 1) for m in range(1, 13)])
CH_Y, CH_H = TOP + 320040, 2377440
gfc = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Emu(RX - 91440), Emu(CH_Y), Emu(RW + 91440), Emu(CH_H), cd)
gfc.name = 'Base and SK by month'
ch = gfc.chart
ch.has_title = False
ch.font.name = 'Arial'; ch.font.size = Pt(10); ch.font.color.rgb = RGBColor(0x26, 0x26, 0x26)
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout = False; ch.legend.font.size = Pt(10)
plot = ch.plots[0]; plot.gap_width = 45; plot.overlap = 100; plot.vary_by_categories = False
GREY, GREY_F, RED, RED_F = RGBColor(0xBF, 0xBF, 0xBF), RGBColor(0xE9, 0xE9, 0xE9), RGBColor(0xFF, 0x45, 0x2C), RGBColor(0xFF, 0xB4, 0xA8)
sb, ss = plot.series
for ser, col, colf, lab in ((sb, GREY, GREY_F, RGBColor(0x26, 0x26, 0x26)), (ss, RED, RED_F, RED)):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = col
    pt = ser.points[11]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = colf
    pt.format.line.color.rgb = col; pt.format.line.width = Pt(0.75); pt.format.line.dash_style = MSO_LINE.DASH
    dl = ser.data_labels
    dl.show_value = True; dl.number_format = '0'; dl.number_format_is_linked = False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.font.size = Pt(10); dl.font.color.rgb = lab; dl.font.bold = ser is ss
va = ch.value_axis; va.visible = False; va.has_major_gridlines = False; va.has_minor_gridlines = False
va.maximum_scale = max(B.values()) * 1.12; va.minimum_scale = 0
ca = ch.category_axis; ca.major_tick_mark = XL_TICK_MARK.NONE; ca.tick_labels.font.size = Pt(10)
ca.format.line.color.rgb = GREY; ca.has_major_gridlines = False
cs = ch._chartSpace
for d in cs.iter(qn('a:defRPr')): d.set('lang', 'ru-RU')
# comments
tb = el['TextBox 25']; ps = tb.findall('.//' + qn('a:p'))
p_head, p_sub, p_bul = ps[0], ps[1], ps[2]
body = p_head.getparent()
for p in ps: body.remove(p)
def add_p(tpl, text, bold=None):
    p = copy.deepcopy(tpl); set_runs(p, text, b=bold); body.append(p)
add_p(p_head, 'Комментарии')
add_p(p_sub, f'2026 с прогнозом декабря: СК {fmt(Y["S"])} млн руб. при базе {fmt(Y["B"])} млн руб. ({pct(Y["S"] / Y["B"])}); '
             f'бюджет на выплаты СК — {fmt(BUDGET)} млн руб.')
cnt = lambda d: f'{min(len(d[q]) for q in d)}–{max(len(d[q]) for q in d)}'
add_p(p_bul, 'Ставка — поквартально от оборота РА: 18% от 2 млн руб., +0,6 п.п. за каждый млн руб. сверх 5 млн руб., '
             '+1 п.п. за клиента со второго; не выше 38%')
add_p(p_bul, f'СК получают {cnt(earn)} РА в квартал из {cnt(act)} с оборотом; Q4 — пик года: '
             f'база {fmt(Q[4]["B"])} млн руб. (×{Q[4]["B"] / Q[3]["B"]:.1f} к Q3)'.replace('×' + f'{Q[4]["B"] / Q[3]["B"]:.1f}', '×' + f'{Q[4]["B"] / Q[3]["B"]:.1f}'.replace('.', ',')))
add_p(p_bul, f'CPA-оборот ({fmt(Y["C"])} млн руб.) в базу СК не входит')
add_p(p_bul, 'Без годового бонуса за AdRev (сертифицированные РА, от 120 млн руб. за год; выплата в 2027 г.)')
xfrm(tb, x=RX, y=CH_Y + CH_H + 91440, cx=RW)
tb.find('.//' + qn('p:cNvPr')).set('name', 'SK comments')
# proofing language of every run on the slide
for r in s._element.iter(qn('a:r')):
    t = r.find(qn('a:t'))
    if t is not None and (t.text or '').strip(): r.get_or_add_rPr().set('lang', lang(t.text))
prs.save(OUT)
print('saved', OUT, '| slides', len(prs.slides))
