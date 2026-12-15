"""MBR AdTech (Oct 2026): slide with the base and the super-commission (СК) of advertising agencies (РА) for 2026,
December with benchmarks of the full quarterly bonus (Q4) and the annual AdRev bonus (user, 15.12).

Source (priority): reconciled table 'Премии_РА_2026_свод_обороты__премии.xlsx', sheet 'Премии_расчет':
  per agency x month: 'Выручка за месяц' (agency turnover), 'Уник. клиентов с начала кв.', 'Начисление за месяц' (СК by period
  of turnover; the quarterly cumulative scale re-rates the whole quarter: a month's accrual = quarter-to-date premium - previous).
Working document 'ДС_СК_-_агентства' (secondary): 'Сводная' - payout budget 2026; 'Калькулятор' - parameters of the scale.
Scale (checked: reproduces every rate and premium of the reconciled table):
  quarterly rate = 0 below 2 млн of quarter-to-date turnover; 18% from 2 млн, +0,6 п.п. per full 1 млн above 5 млн;
  +1 п.п. per unique client from the 2nd (at most +5 п.п.); total at most 38% (the reconciled table caps the total, not the volume part).
  annual AdRev bonus (certified agencies, paid Jan-Feb 2027) = 5% of the year's turnover from 120 млн, +1 п.п. per full 20 млн
  above 120 млн, at most 15%. (The calculator's own formula compares rubles with 120 and always gives 15% - the stated rule is used.)
Totals only on the slide (no agency / client detail):
  'Оборот РА' = all turnover in the calculation; 'База СК' = without the CPA line (no СК on CPA, as the table says);
  'СК' = accrual; 'Ставка СК' = СК / База СК.
December = forecast, by agency: turnover = average of October-November (or what is already entered, if more); clients as now;
  СК of December = full Q4 premium by the scale on Oct + Nov + Dec - accrued for Oct-Nov ('full quarterly bonus').
  Annual AdRev bonus = benchmark on the year's turnover with the December forecast, separate row (accrued in December).
Usage: python3 -I mbr_sk_slide.py MBR.pptx SVOD.xlsx WORK.xlsx OUT.pptx
"""
import sys, re, copy, math, openpyxl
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
# ------------------------------------------------------------------ scale (working document, 'Калькулятор')
wc = openpyxl.load_workbook(WORK, data_only=True)['Калькулятор']
assert (wc['A3'].value, wc['A4'].value, wc['A6'].value, wc['A9'].value, wc['A10'].value) == \
       ('от 2 до 5', '+1 млн далее', 'от 2', 'от 120 за год', '+20 млн далее')
BASE, STEP, CL, CL_MAX, TOTAL_MAX = wc['B3'].value, wc['B4'].value, wc['B6'].value, wc['C6'].value, wc['D3'].value
A_BASE, A_STEP, A_MAX = wc['B9'].value, wc['B10'].value, wc['C9'].value
assert (BASE, STEP, CL, CL_MAX, TOTAL_MAX, A_BASE, A_STEP, A_MAX) == (0.18, 0.006, 0.01, 0.05, 0.38, 0.05, 0.01, 0.15)
def q_rate(cum, clients):
    if cum < 2e6: return 0.0
    vol = BASE + (STEP * math.floor((cum - 5e6) / 1e6) if cum >= 5e6 else 0.0)
    return min(TOTAL_MAX, vol + CL * min(max(clients - 1, 0), CL_MAX / CL))
def a_rate(year):
    return 0.0 if year < 120e6 else min(A_MAX, A_BASE + A_STEP * math.floor((year - 120e6) / 20e6))
# ------------------------------------------------------------------ data (reconciled table)
ws = openpyxl.load_workbook(SVOD, data_only=True)['Премии_расчет']
hdr = [c.value for c in ws[1]]
assert hdr[:12] == ['Наименование РА', 'Квартал', 'Месяц №', 'Месяц', 'Выручка за месяц', 'Выручка накоп. с начала кв.',
                    'Уник. клиентов с начала кв.', 'Ставка по объему', 'Бонус за клиентов', 'Ставка, %', 'Премия накоп. с начала кв.',
                    'Начисление за месяц'], hdr
rows = [r for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]
is_cpa = lambda name: re.search(r'(СРА|CPA)\s*$', name.strip()) is not None
cpa_names = {r[0] for r in rows if is_cpa(r[0])}
assert len(cpa_names) == 1 and all(num(r[11]) == 0 for r in rows if r[0] in cpa_names), cpa_names
T, C, S = defaultdict(float), defaultdict(float), defaultdict(float)          # by month, руб: turnover, CPA turnover, СК
AG = defaultdict(lambda: defaultdict(float)); ACC = defaultdict(float); CLI = defaultdict(float)
act, earn = defaultdict(set), defaultdict(set)
for r in rows:
    m, q = int(r[2]), int(r[1]); assert q == (m - 1) // 3 + 1
    T[m] += num(r[4]); S[m] += num(r[11])
    if r[0] in cpa_names: C[m] += num(r[4]); continue
    AG[r[0]][m] += num(r[4]); ACC[(r[0], m)] += num(r[11])
    if q == 4: CLI[r[0]] = max(CLI[r[0]], num(r[6]))
    if num(r[4]): act[q].add(r[0])
    if num(r[11]): earn[q].add(r[0])
    if num(r[5]) or num(r[10]):                                              # the scale reproduces the table
        assert abs(q_rate(num(r[5]), num(r[6])) * num(r[5]) - num(r[10])) < 1, (r[0], r[3], r[5], r[6], r[10])
dec_in = {'T': T[12] / 1e6, 'B': (T[12] - C[12]) / 1e6, 'S': S[12] / 1e6}  # already entered for December (preliminary)
# December by agency, full Q4 premium
DEC = {a: max((v[10] + v[11]) / 2, v[12]) for a, v in AG.items()}
q4_full = sum(q_rate(v[10] + v[11] + DEC[a], CLI[a]) * (v[10] + v[11] + DEC[a]) for a, v in AG.items())
q4_acc_on = sum(ACC[(a, 10)] + ACC[(a, 11)] for a in AG)
YEAR = {a: sum(v[m] for m in range(1, 12)) + DEC[a] for a, v in AG.items()}
ANNUAL = sum(a_rate(t) * t for t in YEAR.values()) / 1e6
n_annual = sum(1 for t in YEAR.values() if t >= 120e6)
gap_annual = (120e6 - max(t for t in YEAR.values() if t < 120e6)) / 1e6
for a in AG:                                                                # newly earning in Q4 with December
    if q_rate(AG[a][10] + AG[a][11] + DEC[a], CLI[a]) > 0: earn['4f'].add(a)
C[12] = (C[10] + C[11]) / 2; T[12] = sum(DEC.values()) + C[12]; S[12] = q4_full - q4_acc_on
mln = lambda d: {k: v / 1e6 for k, v in d.items()}
T, C, S = mln(T), mln(C), mln(S)
B = {m: T[m] - C[m] for m in range(1, 13)}
assert T[12] >= dec_in['T'] and S[12] >= dec_in['S'], (T[12], S[12], dec_in)
Q = {q: {k: sum(D[m] for m in range(3 * q - 2, 3 * q + 1)) for k, D in (('T', T), ('B', B), ('S', S), ('C', C))} for q in (1, 2, 3, 4)}
Y = {k: sum(Q[q][k] for q in Q) for k in ('T', 'B', 'S', 'C')}
Y['SA'] = Y['S'] + ANNUAL                                                    # with the annual bonus
wk = openpyxl.load_workbook(WORK, data_only=True)['Сводная']
assert str(wk['A1'].value).strip() == 'Бюджет на выплаты'
BUDGET = wk['A3'].value / 1e6
print('months (turnover / base / СК):', [(m, round(T[m], 1), round(B[m], 1), round(S[m], 2)) for m in range(1, 13)])
print('Q4 full by scale', round(q4_full / 1e6, 2), '| accrued Oct-Nov', round(q4_acc_on / 1e6, 2), '| Dec СК', round(S[12], 2),
      '| annual bonus', round(ANNUAL, 2), 'agencies', n_annual, 'gap of the next', round(gap_annual, 1))
print('quarters:', {q: {k: round(v, 2) for k, v in Q[q].items()} for q in Q}, 'year:', {k: round(v, 2) for k, v in Y.items()})
print('Dec entered', {k: round(v, 2) for k, v in dec_in.items()}, '| budget', BUDGET)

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
def set_fill(tc):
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
by_name = {sh.name: sh for sh in src.shapes}
need = ['Текст 1', 'Номер слайда 2', 'Google Shape;326;p48', 'Chart title', 'TextBox 25', 'Rounded Rectangle 4']
assert all(n in by_name for n in need), [n for n in need if n not in by_name]
s = prs.slides.add_slide(src.slide_layout)
tree = s.shapes._spTree
for sh in list(s.shapes): tree.remove(sh._element)
el = {n: strip_ids(copy.deepcopy(by_name[n]._element)) for n in need}
for n in need: tree.append(el[n])
L, TOP, W, RX, RW = 457200, 603504, 5440676, 6355080, 5440680
set_runs(el['Текст 1'], f'Супер-комиссия РА 2026: {fmt(Y["SA"])} млн руб., {pct(Y["SA"] / Y["B"])} от базы СК')
fld = el['Номер слайда 2'].find('.//' + qn('a:fld')); fld.find(qn('a:t')).text = str(len(prs.slides))
# table
gf = el['Google Shape;326;p48']; tbl = gf.find('.//' + qn('a:tbl'))
trs = tbl.findall(qn('a:tr'))
assert len(trs) == 11 and len(tbl.find(qn('a:tblGrid'))) == 6
t_hdr, t_first, t_norm, t_total = trs[0], trs[1], trs[2], trs[10]
for tr in trs[1:]: tbl.remove(tr)
for tc, text in zip(t_hdr.findall(qn('a:tc')), ['Супер-комиссия, млн руб.', 'Оборот РА', 'База СК', None, 'СК', 'Ставка СК']):
    if text is not None: set_runs(tc, text)
MON = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь (прогноз)*']
def add_row(tpl, label, t, b, sk, bold=None, italic=None, fill=False):
    tr = copy.deepcopy(tpl)
    vals = [label, fmt(t) if t is not None else '-', fmt(b) if b is not None else '-', None, fmt(sk), pct(sk / b) if b else '-']
    for tc, text in zip(tr.findall(qn('a:tc')), vals):
        if text is None: continue
        set_runs(tc, text, b=bold, i=italic)
        if fill: set_fill(tc)
    tbl.append(tr)
first = True
for q in (1, 2, 3, 4):
    for m in range(3 * q - 2, 3 * q + 1):
        add_row(t_first if first else t_norm, MON[m - 1], T[m], B[m], S[m], bold=False, italic=(m == 12)); first = False
    add_row(t_norm, f'Q{q}', Q[q]['T'], Q[q]['B'], Q[q]['S'], bold=True, fill=True)
add_row(t_norm, 'Годовой бонус AdRev (ориентир)**', None, None, ANNUAL, bold=False, italic=True)
add_row(t_total, '2026', Y['T'], Y['B'], Y['SA'], bold=True)
n_rows = len(tbl.findall(qn('a:tr'))); RH = 182880
for tr in tbl.findall(qn('a:tr')): tr.set('h', str(RH))
xfrm(gf, x=L, y=TOP, cx=W, cy=n_rows * RH)
gf.find('.//' + qn('p:cNvPr')).set('name', 'SK by month')
# note box under the table: December forecast and the annual bonus
nb = el['Rounded Rectangle 4']
note = (f'* Декабрь: оборот = среднее за окт–ноя по каждому РА; СК = полный бонус Q4 по шкале ({fmt(q4_full / 1e6)} млн руб.) '
        f'минус начисленное за окт–ноя ({fmt(q4_acc_on / 1e6)})')
set_runs(nb, note)
p1 = nb.find('.//' + qn('a:p')); p2 = copy.deepcopy(p1); p1.addnext(p2)
set_runs(p2, '** Для сертифицированных РА, выплата в январе–феврале 2027 г.')
xfrm(nb, x=L, y=TOP + n_rows * RH + 182880, cx=W, cy=640080)
nb.find('.//' + qn('p:cNvPr')).set('name', 'December forecast note')
# chart title + native chart: months + the annual bonus as the last bar
ct = el['Chart title']; set_runs(ct, 'База СК и начисленная СК по месяцам, млн руб.'); xfrm(ct, x=RX, y=TOP - 45720, cx=RW)
cd = CategoryChartData()
cd.categories = ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя', 'Дек*', 'Год. бонус']
cd.add_series('База СК', [round(B[m], 4) for m in range(1, 13)] + [None])                # labels '0' = table's rounding
cd.add_series('СК', [round(S[m], 4) for m in range(1, 13)] + [round(ANNUAL, 4)])
CH_Y, CH_H = TOP + 320040, 2377440
gfc = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Emu(RX - 91440), Emu(CH_Y), Emu(RW + 91440), Emu(CH_H), cd)
gfc.name = 'Base and SK by month'
ch = gfc.chart
ch.has_title = False
ch.font.name = 'Arial'; ch.font.size = Pt(10); ch.font.color.rgb = RGBColor(0x26, 0x26, 0x26)
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout = False; ch.legend.font.size = Pt(10)
plot = ch.plots[0]; plot.gap_width = 45; plot.overlap = 100; plot.vary_by_categories = False
BLACK = RGBColor(0x26, 0x26, 0x26)
GREY, GREY_F, RED, RED_F = RGBColor(0xBF, 0xBF, 0xBF), RGBColor(0xE9, 0xE9, 0xE9), RGBColor(0xFF, 0x45, 0x2C), RGBColor(0xFF, 0xB4, 0xA8)
sb, ss = plot.series
for ser, col, colf, lab in ((sb, GREY, GREY_F, BLACK), (ss, RED, RED_F, RED)):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = col
    pt = ser.points[11]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = colf
    pt.format.line.color.rgb = col; pt.format.line.width = Pt(0.75); pt.format.line.dash_style = MSO_LINE.DASH
    dl = ser.data_labels
    dl.show_value = True; dl.number_format = '0'; dl.number_format_is_linked = False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.font.size = Pt(10); dl.font.color.rgb = lab; dl.font.bold = ser is ss
pa = ss.points[12]; pa.format.fill.solid(); pa.format.fill.fore_color.rgb = RED_F                 # annual bonus: benchmark
pa.format.line.color.rgb = RED; pa.format.line.width = Pt(0.75); pa.format.line.dash_style = MSO_LINE.DASH
va = ch.value_axis; va.visible = False; va.has_major_gridlines = False; va.has_minor_gridlines = False
va.maximum_scale = max(B.values()) * 1.12; va.minimum_scale = 0
ca = ch.category_axis; ca.major_tick_mark = XL_TICK_MARK.NONE; ca.tick_labels.font.size = Pt(10)
ca.format.line.color.rgb = GREY; ca.has_major_gridlines = False
for d in ch._chartSpace.iter(qn('a:defRPr')): d.set('lang', 'ru-RU')
# comments
tb = el['TextBox 25']; ps = tb.findall('.//' + qn('a:p'))
p_head, p_sub, p_bul = ps[0], ps[1], ps[2]
body = p_head.getparent()
for p in ps: body.remove(p)
def add_p(tpl, text, bold=None):
    p = copy.deepcopy(tpl); set_runs(p, text, b=bold); body.append(p)
cnt = lambda d, ks: f'{min(len(d[k]) for k in ks)}–{max(len(d[k]) for k in ks)}'
add_p(p_head, 'Комментарии')
add_p(p_sub, f'2026 с прогнозом декабря: СК {fmt(Y["SA"])} млн руб. при базе {fmt(Y["B"])} млн руб. ({pct(Y["SA"] / Y["B"])}), '
             f'в т.ч. годовой бонус {fmt(ANNUAL)} млн руб.; бюджет на выплаты СК — {fmt(BUDGET)} млн руб.')
add_p(p_bul, 'Квартальная ставка: 18% от 2 млн руб., +0,6 п.п. за каждый млн руб. сверх 5 млн, +1 п.п. за клиента со второго; до 38%. '
             'С ростом оборота ставка пересчитывается на весь квартал')
add_p(p_bul, f'Годовой бонус: 5% от оборота за год от 120 млн руб., +1 п.п. за каждые 20 млн руб. сверх, до 15%; '
             f'порог проходят {n_annual} РА, ещё одно — в {fmt(gap_annual)} млн руб. от него')
add_p(p_bul, f'СК получают {cnt(earn, (1, 2, 3))} РА в квартал из {cnt(act, (1, 2, 3, 4))} с оборотом; '
             f'CPA-оборот ({fmt(Y["C"])} млн руб.) в базу СК не входит')
xfrm(tb, x=RX, y=CH_Y + CH_H + 91440, cx=RW)
tb.find('.//' + qn('p:cNvPr')).set('name', 'SK comments')
for r in s._element.iter(qn('a:r')):                                     # proofing language of every run
    t = r.find(qn('a:t'))
    if t is not None and (t.text or '').strip(): r.get_or_add_rPr().set('lang', lang(t.text))
prs.save(OUT)
print('saved', OUT, '| slides', len(prs.slides))
