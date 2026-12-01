"""KPI_Comm deck: E-com slide (KPI fact + forecast, M+ e-com, fintech) and two reference slides by month 2026.

Usage: python3 -I kpi_comm_monthly_slides.py SRC.pptx OUT.pptx mon.pkl   (mon.pkl from kpi_comm_monthly_data.py)
"""
import sys, os, re, pickle
from lxml import etree
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from slide_dup import dup_slide, title_shape
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

SRC, OUT, MON = sys.argv[1:4]
D = pickle.load(open(MON, 'rb')); B, R, ADD = D['B'], D['R'], D['ADD']
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
E = 914400
MONTHS = ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя', 'Дек']

# ---------------- formatting helpers
def fmt(v):
    if v is None: return '-'
    n = round(v)
    return f'{n:,}'.replace(',', ' ') if n else '0'
def fpct(v):
    if v is None: return '-'
    n = round(v * 100)
    return '0%' if n == 0 else f'{n:+d}%'
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
LN = {'hdr': '<a:{s} w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:prstDash val="solid"/><a:round/><a:headEnd type="none" w="med" len="med"/><a:tailEnd type="none" w="med" len="med"/></a:{s}>',
      'dot': '<a:{s} w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="accent4"/></a:solidFill><a:prstDash val="sysDot"/><a:round/><a:headEnd type="none" w="med" len="med"/><a:tailEnd type="none" w="med" len="med"/></a:{s}>',
      'white': '<a:{s} w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:prstDash val="solid"/><a:round/><a:headEnd type="none" w="med" len="med"/><a:tailEnd type="none" w="med" len="med"/></a:{s}>',
      'none': '<a:{s} w="0"><a:noFill/></a:{s}>'}
def rpr(t, sz, b, col):
    fill = '<a:solidFill><a:schemeClr val="tx2"/></a:solidFill>' if col == 'tx2' else f'<a:solidFill><a:srgbClr val="{col}"/></a:solidFill>'
    return (f'<a:rPr lang="{lang(t)}" sz="{sz}" b="{int(b)}" i="0" u="none" strike="noStrike" cap="none" dirty="0">{fill}'
            '<a:latin typeface="+mn-lt"/><a:ea typeface="Montserrat"/><a:cs typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/>'
            '<a:sym typeface="Montserrat"/></a:rPr>')
def tc(text='', sz=1100, b=False, col='000000', algn='ctr', fill=None, lnT='none', lnB='none', span=None, merge=None):
    attrs = ''
    if span: attrs += f' {span[0]}="{span[1]}"'
    if merge: attrs += f' {merge}="1"'
    run = f'<a:r>{rpr(text, sz, b, col)}<a:t xml:space="preserve">{text}</a:t></a:r>' if text else ''
    mar = ' marL="45720"' if algn == 'l' else ''
    fl = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else '<a:noFill/>'
    return (f'<a:tc{attrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr{mar} algn="{algn}"><a:buNone/></a:pPr>{run}'
            f'<a:endParaRPr lang="ru-RU" sz="{sz}" dirty="0"/></a:p></a:txBody>'
            f'<a:tcPr marL="0" marR="0" marT="0" marB="0" anchor="ctr">{LN["none"].format(s="lnL")}{LN["none"].format(s="lnR")}'
            f'{LN[lnT].format(s="lnT")}{LN[lnB].format(s="lnB")}{fl}</a:tcPr></a:tc>')

def build_table(slide, name, x, y, widths, row_h, header, rows, spacer):
    """header: two rows of (col, text, span) ; rows: list of (kind, label, [values...]) kind in tot/sub/add/cum."""
    nC, nR = len(widths), 2 + len(rows)
    gf = slide.shapes.add_table(nR, nC, Emu(x), Emu(y), Emu(sum(widths)), Emu(row_h * nR))
    gf.name = name
    tbl = gf.table._tbl
    for el in list(tbl): tbl.remove(el)
    tbl.append(etree.fromstring(f'<a:tblPr xmlns:a="{A}"><a:noFill/></a:tblPr>'))
    tbl.append(etree.fromstring(f'<a:tblGrid xmlns:a="{A}">' + ''.join(f'<a:gridCol w="{w}"/>' for w in widths) + '</a:tblGrid>'))
    trs = []
    # header row 0: groups; header row 1: column captions
    h0, h1 = header
    cells0 = [None] * nC
    cells0[0] = tc(h0[0], 1100, True, 'tx2', 'l', span=('rowSpan', 2))
    for c, text, span in h0[1:]:
        cells0[c] = tc(text, 1100, True, 'tx2', lnB='hdr', span=('gridSpan', span) if span > 1 else None)
        for k in range(1, span): cells0[c + k] = tc(lnB='hdr', merge='hMerge')
    for c in range(nC):
        if cells0[c] is None: cells0[c] = tc()
    trs.append(cells0)
    cells1 = [tc(merge='vMerge')] + [tc(h1[c - 1], 1050, True, 'tx2', lnT='hdr', lnB='hdr') if c != spacer else tc() for c in range(1, nC)]
    trs.append(cells1)
    kinds = [k for k, _, _ in rows]
    for i, (kind, label, vals) in enumerate(rows):
        bold = kind in ('tot', 'cum')
        fill = {'tot': 'D8D8D8', 'cum': 'F2F2F2'}.get(kind)
        top = 'hdr' if i == 0 else 'dot'
        cells = []
        for c in range(nC):
            if c == spacer: cells.append(tc()); continue
            if c == 0:
                lf = fill or ('F2F2F2' if kind == 'sub' else None)
                t_ = 'white' if (kind == 'sub' and i and kinds[i - 1] == 'sub') else top
                b_ = 'white' if (kind == 'sub' and i + 1 < len(rows) and kinds[i + 1] == 'sub') else 'dot'
                txt = ('   ' + label) if kind == 'sub' else label
                cells.append(tc(txt, 1100, bold, '000000', 'l', fill=lf, lnT=t_, lnB=b_)); continue
            v = vals[c - 1]
            cf = v[1] if isinstance(v, tuple) else None
            txt = v[0] if isinstance(v, tuple) else v
            cells.append(tc(txt, 1100, bold, '000000', fill=cf or fill, lnT=top, lnB='dot'))
        trs.append(cells)
    for r, cells in enumerate(trs):
        tbl.append(etree.fromstring(f'<a:tr xmlns:a="{A}" h="{row_h}">' + ''.join(cells) + '</a:tr>'))
    return gf

def textbox(slide, x, y, w, h, paras, name):
    tb = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h)); tb.name = name
    tf = tb.text_frame; tf.word_wrap = True
    for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'): setattr(tf, m, 0)
    for i, (text, sz, b, col) in enumerate(paras):
        pa = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        r = pa.add_run(); r.text = text; r.font.size = Pt(sz / 100); r.font.bold = b; r.font.color.rgb = RGBColor.from_string(col)
        r._r.get_or_add_rPr().set('lang', lang(text))
        if i: pa.space_before = Pt(3)
    return tb

def new_slide(p, src, title, pos):
    s = dup_slide(p, src)
    for sh in list(s.shapes):
        if sh.has_table or sh.name.startswith('TextBox'): sh._element.getparent().remove(sh._element)
    t = title_shape(s).text_frame.paragraphs[0]
    for r in t.runs[1:]: r._r.getparent().remove(r._r)
    t.runs[0].text = title; t.runs[0]._r.get_or_add_rPr().set('lang', 'ru-RU')
    lst = p.slides._sldIdLst; items = list(lst)
    me = [e for e in items if p.part.related_part(e.get(qn('r:id'))) is s.part][0]
    lst.remove(me); lst.insert(pos, me)
    return s

p = Presentation(SRC)
assert len(p.slides) == 3
src = p.slides[2]
X0, W0 = int(0.40 * E), int(12.53 * E)
GREY = '595959'

# ================= E-com slide
mp, fo, fx = ADD['mp_ecom'], ADD['ft_ok'], ADD['ft_ex']
def cols(a):                                    # 10M, Nov, Dec, 10+2
    return [sum(a[:10]), a[10], a[11], sum(a)]
eS = [B[('ecom', 'S')][m] - (mp[m] if m < 10 else 0) for m in range(12)]   # e-com suppliers without M+ (fact incl. M+; APP forecast has none)
eN = B[('ecom', 'N')]
base = [eS[m] + eN[m] for m in range(12)]
TG = 4831.0                                                  # target E-com suppliers 2026 ('2026 Plan AdTech')
rS, rN = cols(eS), cols(eN)
rB = [a + b for a, b in zip(rS, rN)]
adds = [('+ М+ поставщики (РН E-com)', cols(mp), 'E-com с М+'),
        ('+ Финтех подтверждённый (в выручке)', cols(fo), 'E-com с М+ и финтехом'),
        ('+ Финтех исключённый (риск зачёта Мпэй)', cols(fx), 'E-com со всем финтехом')]
rows = [('tot', 'E-com: основной КПЭ (без М+)', [fmt(v) for v in rB] + ['', '-', '-', '-']),
        ('sub', 'Поставщики', [fmt(v) for v in rS] + ['', fmt(TG), fpct(rS[3] / TG - 1), '-']),
        ('sub', 'Не поставщики', [fmt(v) for v in rN] + ['', '-', '-', '-'])]
cum = rB[:]
for lab, a, lab_c in adds:
    cum = [x + y for x, y in zip(cum, a)]
    rows.append(('add', lab, ['+' + fmt(v) if round(v) > 0 else fmt(v) for v in a] + ['', '-', '-', fpct(a[3] / rB[3])]))
    rows.append(('cum', lab_c, [fmt(v) for v in cum] + ['', '-', '-', fpct(cum[3] / rB[3] - 1)]))
gfill = lambda txt: ('CCFFCC' if int(txt.replace('%', '').replace('+', '')) > 5 else 'FFEB9C' if int(txt.replace('%', '').replace('+', '')) >= -5 else 'FFC7CE')
rows[1][2][6] = (rows[1][2][6], gfill(rows[1][2][6]))
es = new_slide(p, src, f'E-com 10+2: КПЭ {fmt(rB[3])} млн, с М+ и финтехом – до {fmt(cum[3])} млн руб.'.replace(' млн', '\u00a0млн').replace(' руб', '\u00a0руб').replace(f'{fmt(rB[3])}', fmt(rB[3]).replace(' ', '\u00a0')).replace(f'{fmt(cum[3])}', fmt(cum[3]).replace(' ', '\u00a0')), 3)
W = [int(3.33 * E)] + [int(1.13 * E)] * 4 + [int(0.12 * E)] + [int(1.13 * E)] * 3
W[-1] = W0 - sum(W[:-1])
hdr = (('2026, млн руб.', (1, 'Факт', 1), (2, 'Прогноз', 2), (4, 'Факт + прогноз', 1), (6, 'Таргет', 1), (7, 'Отклонение', 2)),
       ['10М', 'Ноя', 'Дек', '10+2', '', '2026', '10+2 vs таргет', 'к основному КПЭ'])
y0 = int(1.21 * E)
textbox(es, X0, int(0.82 * E), W0, int(0.30 * E),
        [('Под основным КПЭ – М+ поставщиков E-com и финтех; после каждой строки – итог выручки E-com', 1200, True, '000000')], 'Подзаголовок')
gt = build_table(es, 'E-com KPI and add-ons', X0, y0, W, int(0.36 * E), hdr, rows, spacer=5)
fy = y0 + int(0.36 * E) * (2 + len(rows)) + int(0.18 * E)
notes = [
    'Основной КПЭ – выручка на РН E-com без М+ и без не РН AdTech: факт 10М – PL AdTech, прогноз ноя–дек – мастер (APP; не поставщики – сегменты мастера). '
    f'На слайдах 1–2 строка «РН E-com» включает М+ поставщиков ({fmt(sum(mp[:10]))} млн за 10М). С не РН AdTech E-com выше на {fmt(sum(R[("ecom", "T")][:10]))} млн за 10М и {fmt(sum(R[("ecom", "T")]))} млн за 10+2.',
    'М+ поставщики (РН E-com) – доходы по инвентарю М+ на РН E-com. Финтех подтверждённый – доход 1С «ФинТех» (июль–октябрь), уже в выручке AdTech в строке Other. '
    'Финтех исключённый – суммы 1С «М+» за август–октябрь на подтверждении из-за риска зачёта Мпэй, из выручки исключены.',
    'Прогноз ноя–дек по дополнительным строкам – среднее за август–октябрь, как в мастере для М+ и Other. Таргет – E-com поставщики, «2026 Plan AdTech».']
textbox(es, X0, fy, W0, int(1.2 * E), [(t, 1000, False, GREY) for t in notes], 'Примечания')

# ================= monthly reference slides (same metrics as slides 1-2)
NAMES = [('tot', ('total', 'T'), 'Общая выручка (без М+)'), ('sub', ('total', 'S'), 'Поставщики'), ('sub', ('total', 'N'), 'Не поставщики'),
         ('tot', ('ecom', 'T'), 'РН E-com'), ('sub', ('ecom', 'S'), 'Поставщики'), ('sub', ('ecom', 'N'), 'Не поставщики'),
         ('tot', ('instore', 'T'), 'Instore digital'), ('sub', ('instore', 'S'), 'Поставщики'), ('sub', ('instore', 'N'), 'Не поставщики'),
         ('tot', ('dmp', 'T'), 'DMP'), ('tot', ('online', 'T'), 'Online+DMP')]
WM = [int(2.25 * E)] + [int(0.716 * E)] * 12 + [int(0.10 * E)] + [int(0.716 * E)] * 2
WM[-1] = W0 - sum(WM[:-1])
hdrm = (('2026, млн руб.', (1, 'Факт', 10), (11, 'Прогноз', 2), (14, 'Итого', 2)), MONTHS + ['', '10М', '10+2'])
for k, (variant, with_r) in enumerate((('без не РН AdTech', False), ('с не РН AdTech', True))):
    rows_m = []
    for kind, key, label in NAMES:
        a = [B[key][m] + (R[key][m] if with_r else 0) for m in range(12)]
        rows_m.append((kind, label, [fmt(v) for v in a] + ['', fmt(sum(a[:10])), fmt(sum(a))]))
    ms = new_slide(p, src, f'Справочно: КПЭ коммерции по месяцам 2026, {variant}', 4 + k)
    gm = build_table(ms, f'Commerce KPI by month {k + 1}', X0, int(0.95 * E), WM, int(0.33 * E), hdrm, rows_m, spacer=13)
    fy = int(0.95 * E) + int(0.33 * E) * (2 + len(rows_m)) + int(0.18 * E)
    note = ('Факт янв–окт: общая выручка – сегменты мастера (без М+), направления – PL AdTech' + ('; не РН AdTech – расшифровка УО' if with_r else '')
            + '. Прогноз ноя–дек – мастер, октябрь (финальная версия). Итоги 10М и 10+2 совпадают со слайдами 1 и 2.')
    textbox(ms, X0, fy, W0, int(0.5 * E), [(note, 1000, False, GREY)], 'Примечания')
# checks: 10M and 10+2 columns of the monthly slides = slides 1 and 2 (columns 'без' / 'с не РН AdTech')
def tab(s):
    t = [sh for sh in s.shapes if sh.has_table][0].table
    return [[t.cell(r, c).text.strip('\u00a0 ') for c in range(len(t.columns))] for r in range(len(t.rows))]
s1, s2 = tab(p.slides[0]), tab(p.slides[1])
for k in range(2):
    mt = tab(p.slides[4 + k])
    for i, (kind, key, label) in enumerate(NAMES):
        r = mt[2 + i]
        assert r[0] == label and s1[2 + i][0] == label and s2[2 + i][0] == label, (r[0], s1[2 + i][0])
        assert r[14] == s1[2 + i][1 + k] and r[15] == s2[2 + i][1 + k], (k, label, r[14], s1[2 + i][1 + k], r[15], s2[2 + i][1 + k])
print('monthly slides tie to slides 1-2: OK')
p.save(OUT)
print('E-com rows:'); [print(' ', r[1], r[2][:4], r[2][5:]) for r in rows]
print('saved', OUT, len(p.slides))
