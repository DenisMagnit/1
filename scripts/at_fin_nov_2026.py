"""AT FIN business review: October deck (AT_FIN_OCT_2026) -> November (11М, 11+1) from Master_AT_Nov_v6 (user, 18.12).

User decisions: period November / 11М / 11+1; comments recomputed from the master's '10 PL' articles; slides 1-2 untouched.
Sources (master v6): '13 Для слайда' (month / YTD / YTG / year blocks, monthly T:AE), '10 PL' (directions, articles, BU by month,
risk by direction), '12 Сегменты' 60-67 (non-RN AdTech by segment), '14 Триггеры' (KPI).
Non-RN AdTech: outside revenue, EBITDA and triggers, as in the October deck; November is preliminary (user, 17.12).
Directions (slides 7-10): project + its 'на РН Еком / на РН AdTech' row; Instore digital 2.0 is merged in v6 -> row removed.
Usage: python3 -I at_fin_nov_2026.py AT_FIN_OCT.pptx MASTER_v6.xlsx OUT.pptx
"""
import sys, re, io, copy, math, textwrap, openpyxl
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

DECK, MASTER, OUT = sys.argv[1:4]
NOV, DEC = 10, 11
M11 = list(range(11)); M10 = list(range(10))
# ======================= master v6
wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
assert wb['01 Config']['B6'].value == 11 and wb['13 Для слайда']['B4'].value == 11
SD = {}
for r in wb['13 Для слайда'].iter_rows(min_row=8, max_row=32, max_col=31, values_only=True):
    SD[str(r[0]).strip()] = {'mBU': r[1], 'mACT': r[2], 'yBU': r[5], 'yACT': r[6], 'gBU': r[9], 'gFC': r[10], 'BU': r[13], 'FY': r[14],
                             'mon': [x or 0 for x in r[19:31]]}
ROWS_SD = ['Incremental Revenue', 'Non-vendor Revenue', 'E-comm Revenue', 'Non-E-comm Revenue', 'Gross Revenue',
           'Еком/Поставщики/База', 'Еком/Поставщики/Инкремент', 'Еком/Не поставщики/База', 'Еком/Не поставщики/Инкремент',
           'Не еком/Поставщики/База', 'Не еком/Поставщики/Инкремент', 'Не еком/Не поставщики/База', 'Не еком/Не поставщики/Инкремент',
           'OPEX', 'PEX', 'Other PEX', 'Marketing (вкл. Direct cost)', 'Other OPEX', 'IT', 'EBITDA', 'CAPEX', 'AT Platform', 'Instore digital', 'FCF',
           'Increment EBITDA']
assert list(SD) == ROWS_SD, list(SD)
for k, d in SD.items():                                                    # blocks = sums of the monthly values
    assert abs(sum(d['mon'][:11]) - d['yACT']) < 1e-6 and abs(d['mon'][NOV] - d['mACT']) < 1e-6 and abs(sum(d['mon']) - d['FY']) < 1e-6, k
PL, PLB, RISK = {}, {}, {}
PLROWS = {}
for i, r in enumerate(wb['10 PL'].iter_rows(min_row=4, max_row=95, max_col=36, values_only=True), 4):
    mv = lambda a, b: [(x or 0) / 1e6 if isinstance(x, (int, float)) else 0.0 for x in r[a:b]]
    PLROWS[i] = (r[0], r[1], r[3], mv(4, 16), mv(24, 36))
    if r[0] == 'Revenue' and r[1] == 'Выручка': PL[r[3]], PLB[r[3]] = mv(4, 16), mv(24, 36)
    elif r[1] == 'Gross Revenue': PL['Gross'], PLB['Gross'] = mv(4, 16), mv(24, 36)
    elif r[0] == 'Риск' and r[1] == 'Выручка': RISK[r[3]] = mv(4, 16)
SG = {r[1]: [x or 0 for x in r[2:14]] for r in wb['12 Сегменты'].iter_rows(min_row=60, max_row=67, max_col=14, values_only=True)}
SEG = ROWS_SD[5:13]
assert set(SG) == set(SEG)
RT = [sum(SG[k][m] for k in SEG) for m in range(12)]                       # non-RN total
assert all(abs(RT[m] - sum(v[m] for v in RISK.values())) < 1e-6 for m in range(12))
R = {'Incremental Revenue': [SG[SEG[1]][m] + SG[SEG[3]][m] + SG[SEG[5]][m] + SG[SEG[7]][m] for m in range(12)],
     'Non-vendor Revenue': [SG[SEG[2]][m] + SG[SEG[3]][m] + SG[SEG[6]][m] + SG[SEG[7]][m] for m in range(12)],
     'E-comm Revenue': [sum(SG[k][m] for k in SEG[0:4]) for m in range(12)], 'Non-E-comm Revenue': [sum(SG[k][m] for k in SEG[4:8]) for m in range(12)],
     'Gross Revenue': RT, 'EBITDA': RT, 'FCF': RT}
R['Increment EBITDA'] = R['Incremental Revenue']                            # Increment EBITDA = EBITDA − bases (e-com and non-e-com)
for k in SEG: R[k] = SG[k]
assert all(abs(SD['Increment EBITDA']['mon'][m] - (SD['EBITDA']['mon'][m] - SD[SEG[0]]['mon'][m] - SD[SEG[4]]['mon'][m])) < 1e-6 for m in range(12))
rk = lambda k: R.get(k, [0.0] * 12)
TR = wb['14 Триггеры']
TRG = {a: TR[a].value for a in ('F23', 'G23', 'H23', 'I23', 'I24', 'I25', 'F26', 'G26', 'H26', 'I26', 'I27', 'I28', 'F14', 'G14', 'H14', 'I14', 'I15', 'I16',
                                 'F17', 'G17', 'H17', 'I17', 'I18', 'I19', 'M27', 'I9')}
assert TRG['I9'].startswith('3.') and TRG['M27'] == 'Выполнен'
# directions: project + its 'на РН ...' rows
DIR = {'APP': ['APP', 'APP на РН AdTech'], 'MIP': ['MIP'], 'Magnit Market': ['Magnit Market'], 'DMP+Analytics': ['DMP+ Analitycs'],
       'DMP+Online': ['DMP+Online', 'DMP+Online на РН Еком'], 'Instore digital': ['Instore digital', 'Instore digital на РН Еком'],
       'POSM': ['POSM', 'POSM на РН Еком'], 'Other': ['Other', 'Other на РН Еком'],
       'Кроссформатные пакеты': ['Кроссформатные пакеты', 'Кроссформатные пакеты на РН Еком'], 'М+ поставщики': ['М+ поставщики', 'М+ поставщики на РН Еком']}
RDIR = {'APP': 'APP', 'MIP': 'MIP', 'Magnit Market': 'Magnit Market', 'DMP+Analytics': 'DMP+ Analitycs', 'DMP+Online': 'DMP+Online',
        'Instore digital': 'Instore digital', 'POSM': 'POSM', 'Other': 'Other', 'Кроссформатные пакеты': 'Кроссформатные пакеты', 'М+ поставщики': 'М+'}
assert sorted(sum(DIR.values(), [])) == sorted(PL) or set(sum(DIR.values(), [])) == set(k for k in PL if k != 'Gross'), set(PL) - set(sum(DIR.values(), []))
assert abs(sum(RISK['Сверка со сплитом'])) < 1e-9
D = {k: [sum(PL[p][m] for p in v) for m in range(12)] for k, v in DIR.items()}
DB = {k: [sum(PLB[p][m] for p in v) for m in range(12)] for k, v in DIR.items()}
DR = {k: RISK[v] for k, v in RDIR.items()}
assert all(abs(sum(D[k][m] for k in D) - PL['Gross'][m]) < 1e-6 for m in range(12))
GROUPS = {'DMP (Online, Analytics)': ['DMP+Online', 'DMP+Analytics'], 'Пакеты и POSM': ['Кроссформатные пакеты', 'POSM'], 'MIP и Magnit Market': ['MIP', 'Magnit Market']}
def dval(k, m, w=False, bu=False):
    ks = GROUPS.get(k, [k])
    if k == 'Gross Revenue': return (PLB['Gross'][m] if bu else PL['Gross'][m] + (RT[m] if w else 0))
    return sum((DB[x][m] if bu else D[x][m] + (DR[x][m] if w else 0)) for x in ks)
S = lambda f, ms: sum(f(m) for m in ms)

# ======================= formatting
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
def num(v, paren=True):
    if v is None or abs(v) < 1e-9: return '-'
    n = int(abs(v) + 0.5); t = f'{n:,}'.replace(',', ' ')
    return (f' ({t})' if paren else f'-{t}') if v < 0 and n else t
def pct(a, b, sign=False):
    if not b or abs(b) < 1e-9 or a is None: return '-'
    x = round((a / b - 1) * 100); t = f'{abs(x):,}'.replace(',', ' ')
    return ('-' if x < 0 else ('+' if sign and x > 0 else '')) + t + '%'
def sgn(v):
    n = int(abs(v) + 0.5); t = f'{n:,}'.replace(',', ' ')
    return ('+' if v > 0 and n else '-' if v < 0 and n else '') + t
def plain(v):                                                                 # '113' / '-27' (October style in brackets)
    n = int(abs(v) + 0.5); t = f'{n:,}'.replace(',', ' ')
    return ('-' if v < 0 and n else '') + t
log = []
def put(cell, text, sn=None):
    was = cell.text
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    if not runs:
        p_ = cell.text_frame.paragraphs[0]._p; r_ = etree.SubElement(p_, qn('a:r')); etree.SubElement(r_, qn('a:rPr')); etree.SubElement(r_, qn('a:t'))
        end = p_.find(qn('a:endParaRPr'))
        if end is not None: p_.remove(end); p_.append(end)
        runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    if sn and was.strip() != text.strip(): log.append((sn, was, text))
def para_text(pa, text):
    runs = pa.runs
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
def shape(sl, name=None, sid=None):
    return [sh for sh in sl.shapes if (name is None or sh.name == name) and (sid is None or sh.shape_id == sid)][0]
def tables(sl): return [sh for sh in sl.shapes if sh.has_table]
def set_title(sl, text, name='Текст 1'):
    sh = shape(sl, name); pa = sh.text_frame.paragraphs[0]; para_text(pa, text)

p = Presentation(DECK); SL = list(p.slides); assert len(SL) == 14
# ======================= slide 3: KPI
s3 = SL[2]; kt = [sh for sh in tables(s3) if sh.name == 'Таблица 4'][0].table; et = [sh for sh in tables(s3) if sh.name != 'Таблица 4'][0].table
assert kt.cell(0, 4).text == 'Факт 10м 2026'
put(kt.cell(0, 4), 'Факт 11м 2026', 3)
c2 = lambda x: f'{x:.2f}'.replace('.', ',')
p2 = lambda x: f'{x * 100:.2f}'.replace('.', ',') + '%'
for c, a in ((4, 'F23'), (5, 'G23'), (6, 'H23'), (8, 'I23')): put(kt.cell(2, c), c2(TRG[a]), 3)
put(kt.cell(3, 8), p2(TRG['I24']), 3); put(kt.cell(4, 8), f"{round(TRG['I25'] * 100)}%", 3)
for c, a in ((4, 'F26'), (5, 'G26'), (6, 'H26'), (8, 'I26')): put(kt.cell(5, c), c2(TRG[a]), 3)
put(kt.cell(6, 8), p2(TRG['I27']), 3); put(kt.cell(7, 8), f"{round(TRG['I28'] * 100)}%", 3)
put(kt.cell(2, 15), c2(TRG['I14']), 3); put(kt.cell(3, 15), p2(TRG['I15']), 3); put(kt.cell(4, 15), f"{round(TRG['I16'] * 100)}%", 3)
put(kt.cell(5, 15), c2(TRG['I17']), 3); put(kt.cell(6, 15), p2(TRG['I18']), 3); put(kt.cell(7, 15), f"{round(TRG['I19'] * 100)}%", 3)
assert [kt.cell(2, c).text for c in (11, 12, 13)] == ['3,1', '3,4', '4,2'] and [kt.cell(5, c).text for c in (11, 12, 13)] == ['0,8', '1', '1,2']
assert f"{TRG['F14']:.1f}" == '3.1' and f"{TRG['G14']:.1f}" == '3.4' and f"{TRG['H14']:.1f}" == '4.2'
for r, c in ((2, 9), (5, 9), (2, 16), (5, 16)): assert kt.cell(r, c).text == 'On track'
ytd = lambda k: (SD[k]['yBU'], SD[k]['yACT'])
base_e = SD['Еком/Поставщики/База']
EROWS = [('Gross Revenue', (SD['Gross Revenue']['yBU'] - base_e['yBU'], SD['Gross Revenue']['yACT'] - base_e['yACT'])),
         ('Поставщики/Инкремент', ytd('Еком/Поставщики/Инкремент')), ('Не поставщики/Инкремент', ytd('Еком/Не поставщики/Инкремент')),
         ('Поставщики/База', ytd('Не еком/Поставщики/База')), ('Поставщики/Инкремент', ytd('Не еком/Поставщики/Инкремент')),
         ('Не поставщики/Инкремент', ytd('Не еком/Не поставщики/Инкремент')), ('OPEX', ytd('OPEX')),
         ('EBITDA', (SD['EBITDA']['yBU'] - base_e['yBU'], SD['EBITDA']['yACT'] - base_e['yACT']))]
for i, (lab, (b, a)) in enumerate(EROWS, 1):
    assert et.cell(i, 0).text.strip() == lab, (et.cell(i, 0).text, lab)
    put(et.cell(i, 1), num(b), 3); put(et.cell(i, 2), num(a), 3); put(et.cell(i, 4), num(a - b), 3); put(et.cell(i, 5), pct(a, b), 3)
assert abs(EROWS[-1][1][1] / 1000 - TRG['I23']) < 1e-6
# ======================= slide 4: EBITDA cards
s4 = SL[3]
def card(sid_head, sid_wo, sid_w, sid_nr, head, e, bu, r):
    set_text_shape(shape(s4, sid=sid_head), head)
    for sid, v in ((sid_wo, e), (sid_w, e + r)):
        pars = shape(s4, sid=sid).text_frame.paragraphs
        assert pars[0].text.startswith('EBITDA')
        para_text(pars[1], num(v).strip()); para_text(pars[2], f'к BU {num(bu).strip()}: {sgn(v - bu)} ({sgn((v / bu - 1) * 100)}%)')
    set_text_shape(shape(s4, sid=sid_nr), f'Не РН AdTech: {sgn(r)}', keep_first=True)
def set_text_shape(sh, text, keep_first=False):
    pa = sh.text_frame.paragraphs[0]
    if keep_first and len(pa.runs) > 1:                                       # 'Не РН AdTech: ' + bold value
        pa.runs[-1].text = text.split(': ')[1]
        for r in pa.runs[1:-1]: r._r.getparent().remove(r._r)
        pa.runs[0].text = text.split(': ')[0] + ': '
    else: para_text(pa, text)
EB = SD['EBITDA']
card(12, 13, 15, 16, 'Ноябрь 2026', EB['mACT'], EB['mBU'], RT[NOV])
card(18, 19, 21, 22, '11М 2026', EB['yACT'], EB['yBU'], sum(RT[:11]))
card(24, 25, 27, 28, 'Прогноз 2026 (11+1)', EB['FY'], EB['BU'], sum(RT))
# ======================= slides 5-6: PL month / YTD, comments, non-RN note
LAB56 = ['Incremental Revenue', 'Non-vendor Revenue', 'E-com Revenue', 'Non-E-com Revenue', 'Gross Revenue'] + ['Поставщики/База', 'Поставщики/Инкремент',
         'Не поставщики/База', 'Не поставщики/Инкремент'] * 2 + ['OPEX', 'PEX', 'Other PEX', 'Marketing', 'Other OPEX', 'IT', 'EBITDA', 'CAPEX', 'AT Platform',
         'In-store digital', 'FCF', 'Increment EBITDA']
NRROWS = [('Доход не РН AdTech', None), ('Gross Revenue вкл. не РН AdTech', 'Gross Revenue'), ('EBITDA вкл. не РН AdTech', 'EBITDA'),
          ('FCF вкл. не РН AdTech', 'FCF'), ('Increment EBITDA вкл. не РН AdTech', 'Increment EBITDA')]
art = lambda rows, ms: (sum(sum(PLROWS[i][3][m] for m in ms) for i in rows), sum(sum(PLROWS[i][4][m] for m in ms) for i in rows))
NAMES = {27: 'страховые взносы', 28: 'индексация', 29: 'оплата труда', 30: 'премии', 31: 'отпускные', 32: 'годовой STI', 33: 'квартальный STI',
         35: 'матпомощь', 36: 'корпоративные мероприятия', 37: 'ДМС', 38: 'подбор персонала', 39: 'обучение', 40: 'HR-бренд', 41: 'внутренние коммуникации',
         42: 'стажёрские программы', 43: 'резерв отпусков', 54: 'IT', 56: 'аренда', 57: 'сервисный договор', 58: 'рекламный сбор', 62: 'представительские',
         63: 'почтовые услуги', 45: 'PR/GR', 46: 'бизнес-мероприятия', 47: 'маркетинговые исследования', 48: 'маркетинг ВГО', 23: 'вознаграждения РА',
         24: 'вознаграждения блогерам', 72: 'капитализация ФОТ', 73: 'Омни рекламные технологии', 67: 'внедрение системы управления медиаконтентом',
         68: 'фасадные экраны ТТ', 69: 'целевая система управления медиаконтентом', 70: 'фасадный экран БФ', 71: 'интеграция с КСО'}
GRP = {'закупка трафика для перепродажи': [49, 50, 51, 52], 'командировки': [59, 60, 61]}
def items(spec, ms, total, n_same=3, n_opp=2, thr=1.0):
    out = []
    for name, rows in spec:
        a, b = art(rows, ms); out.append((name, a - b))
    same = sorted([x for x in out if (x[1] >= 0) == (total >= 0) and abs(x[1]) >= thr], key=lambda x: -abs(x[1]))[:n_same]
    opp = sorted([x for x in out if (x[1] >= 0) != (total >= 0) and abs(x[1]) >= thr], key=lambda x: -abs(x[1]))[:n_opp]
    f = lambda xs: ', '.join(f'{n} ({sgn(v)})' for n, v in xs)
    return f(same) + (('; ' + f(opp)) if opp else '')
sp = lambda rows: [(NAMES[i], [i]) for i in rows]
def comments(ms):
    d = lambda k: sum(SD[k]['mon'][m] for m in ms) - (SD[k]['mBU'] if ms == [NOV] else SD[k]['yBU'])
    bu0 = lambda k: (SD[k]['mBU'] if ms == [NOV] else SD[k]['yBU'])
    ac = lambda k: sum(SD[k]['mon'][m] for m in ms)
    for k in ('Еком/Поставщики/База',): assert abs(bu0(k)) < 1e-9
    de, dne = d('E-comm Revenue'), d('Non-E-comm Revenue')
    d14, d16, d17, d18, d20 = (d(k) for k in ('Еком/Поставщики/Инкремент', 'Еком/Не поставщики/Инкремент', 'Не еком/Поставщики/База',
                                               'Не еком/Поставщики/Инкремент', 'Не еком/Не поставщики/Инкремент'))
    assert abs(de - ac('Еком/Поставщики/База') - d14 - d16) < 1e-6 and abs(dne - d17 - d18 - d20) < 1e-6
    up = lambda v: 'увеличение' if v >= 0 else 'снижение'
    pex, mkt = d('PEX'), d('Marketing (вкл. Direct cost)')
    oth = d('Other PEX') + d('Other OPEX') + d('IT')
    atp, ins = d('AT Platform'), d('Instore digital')
    chk = lambda rows, tot: abs(art(rows, ms)[0] - art(rows, ms)[1] - tot) < 1e-6
    assert chk(range(27, 34), pex) and chk([23, 24, 45, 46, 47, 48, 49, 50, 51, 52], mkt) and chk(list(range(35, 44)) + [54] + list(range(56, 64)), oth)
    assert chk([72, 73], atp) and chk(range(67, 72), ins)
    thr = 1.0 if ms == [NOV] else 3.0
    return {
        'h1': f'E-com revenue {sgn(de)} млн руб.',
        'b1': [f'Выручка поставщиков FT (база, {plain(ac("Еком/Поставщики/База"))} млн руб.), ', f'инкремент поставщиков сверх базы ({plain(d14)} млн руб.), ',
               f'{up(d16)} реализации не-поставщикам ({plain(d16)} млн руб.)'],
        'h2': f'Non-E-com revenue {sgn(dne)} млн руб.',
        'b2': [f'{up(d17)} реализации поставщикам ({plain(d17)} млн руб.), ', f'{up(d20)} реализации не-поставщикам ({plain(d20)} млн руб.), ',
               f'реклама неактивным в 2025 г. поставщикам ({plain(d18)} млн руб.)'],
        'c3': f'{"Экономия" if pex >= 0 else "Перерасход"} ФОТ {sgn(pex)} млн руб.: ' + items(sp(range(27, 34)), ms, pex, thr=thr),
        'c4': f'{"Экономия" if mkt >= 0 else "Перерасход"} по маркетингу и РА {sgn(mkt)} млн руб.: ' +
              items([('закупка трафика для перепродажи', GRP['закупка трафика для перепродажи'])] + sp([23, 24, 45, 46, 47, 48]), ms, mkt, thr=thr),
        'c5': f'Other PEX, Other OPEX и IT {sgn(oth)} млн руб.: ' +
              items(sp([54, 56, 57, 58, 62, 63] + list(range(35, 44))) + [('командировки', GRP['командировки'])], ms, oth, n_same=3, n_opp=1, thr=min(thr, 1.0) if ms == [NOV] else thr),
        'c6': f'Capex AT Platform {sgn(atp)} млн руб.: ' + items(sp([72, 73]), ms, atp, thr=0.5),
        'c7': f'Сдвиг Capex Instore {sgn(ins)} млн руб.: ' + items(sp(range(67, 72)), ms, ins, n_same=2 if ms == [NOV] else 3, n_opp=1, thr=1.0),
    }
LINE = 167700                                                                 # 11 pt × 1,2 (the October markers: 3 lines = 503 100)
from PIL import ImageFont
FONT = {False: ImageFont.truetype('/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf', 110),
        True: ImageFont.truetype('/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf', 110)}   # metric-compatible with Arial
def wrap_lines(text, avail_pt, bold=False):
    """Greedy word wrap with Arial metrics at 11 pt: number of lines."""
    w = lambda t: FONT[bold].getlength(t) / 10.0
    lines, cur = 1, ''
    for word in text.split(' '):
        cand = (cur + ' ' + word) if cur else word
        if w(cand) <= avail_pt or not cur: cur = cand
        else: lines += 1; cur = word
    return lines
def fill_pl_slide(sn, sl, ms, title, note):
    tb = [sh for sh in tables(sl)][0].table
    assert [tb.cell(r, 0).text.strip() for r in range(1, 26)] == [x.strip() for x in LAB56], [tb.cell(r, 0).text for r in range(1, 26)]
    assert [tb.cell(r, 0).text.strip() for r in range(26, 31)] == [x for x, _ in NRROWS]
    mb = 'mBU' if ms == [NOV] else 'yBU'
    for r, k in enumerate(ROWS_SD, 1):
        b, a = SD[k][mb], sum(SD[k]['mon'][m] for m in ms)
        put(tb.cell(r, 1), num(b), sn); put(tb.cell(r, 2), num(a), sn); put(tb.cell(r, 4), num(a - b), sn); put(tb.cell(r, 5), pct(a, b), sn)
    for r, (lab, k) in enumerate(NRROWS, 26):
        rr = sum(rk(k or 'Gross Revenue')[m] for m in ms)
        if k is None: b, a = 0.0, rr
        else: b, a = SD[k][mb], sum(SD[k]['mon'][m] for m in ms) + rr
        put(tb.cell(r, 1), num(b), sn); put(tb.cell(r, 2), num(a), sn); put(tb.cell(r, 4), num(a - b), sn); put(tb.cell(r, 5), pct(a, b), sn)
    set_title(sl, title)
    cm = comments(ms)
    box = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.startswith('Комментарии')][0]
    P_ = box.text_frame.paragraphs
    assert len(P_) == 21 and all(not ''.join(r.text for r in P_[i].runs) for i in (1, 6, 11, 13, 15, 17, 19))
    para_text(P_[2], cm['h1']); [para_text(P_[3 + i], t) for i, t in enumerate(cm['b1'])]
    para_text(P_[7], cm['h2']); [para_text(P_[8 + i], t) for i, t in enumerate(cm['b2'])]
    for pi, k in ((12, 'c3'), (14, 'c4'), (16, 'c5'), (18, 'c6'), (20, 'c7')):
        para_text(P_[pi], cm[k])
        for r in P_[pi].runs: r.font.bold = False
    # numbered markers next to the comments: one line = 167 700 EMU, as the October layout (5 lines per block 1-2, 3 for a 2-line comment)
    texts = [''.join(r.text for r in P_[i].runs) for i in range(21)]
    rins = box.text_frame._txBody.bodyPr.get('rIns'); rins = int(rins) if rins is not None else 91440
    def avail(i):
        pPr = P_[i]._p.pPr; marL = int(pPr.get('marL', 0)) if pPr is not None else 0
        return (box.width - rins - marL) / 12700.0 - 2                       # pt, 2 pt reserve
    lines = [wrap_lines(texts[i], avail(i), bold=i in (2, 7)) if texts[i] else 1 for i in range(21)]
    marks = sorted([sh for sh in sl.shapes if sh.shape_type == 1 and sh.has_text_frame and sh.text_frame.text.strip().isdigit() and sh.left > 6000000],
                   key=lambda s: int(s.text_frame.text))
    y0 = marks[0].top; heads = [2, 7, 12, 14, 16, 18, 20]
    for mk, h in zip(marks, heads): mk.top = int(y0 + LINE * sum(lines[2:h]))
    bottom = y0 + LINE * sum(lines[2:21])
    nb = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.startswith('Учитывается')][0]
    assert bottom < nb.top + 40000, (sn, bottom, nb.top, lines)
    pa = nb.text_frame.paragraphs[0]; para_text(pa, note)
    return cm, lines
re_ = lambda ms: (sum(R['E-comm Revenue'][m] for m in ms), sum(R['Non-E-comm Revenue'][m] for m in ms))
e5, n5 = re_([NOV]); e6, n6 = re_(M11)
CM5 = fill_pl_slide(5, SL[4], [NOV], 'Ноябрь 2026 Magnit ADS financial review',
                    f'Учитывается отдельно доход AdTech промаркированный не РН AdTech: {num(RT[NOV]).strip()} млн руб. за ноябрь (E-com {num(e5).strip()}, '
                    f'Non-E-com {num(n5).strip()}), данные на уточнении. В выручку, EBITDA и триггеры не входит')
CM6 = fill_pl_slide(6, SL[5], M11, '11М 2026 MAGNIT ADS YTD BU vs YTD ACT',
                    f'Учитывается отдельно доход AdTech промаркированный не РН AdTech: {num(sum(RT[:11])).strip()} млн руб. за 11М (E-com {num(e6).strip()}, '
                    f'Non-E-com {num(n6).strip()}; ноябрь — на уточнении). В выручку, EBITDA и триггеры не входит')
# ======================= slides 7-8: revenue by direction, chart
FACT_ROWS = ['APP', 'Instore digital', 'DMP+Online', 'DMP+Analytics', 'Кроссформатные пакеты', 'POSM', 'Other', 'MIP и Magnit Market', 'М+ поставщики', 'Gross Revenue']
FC_ROWS = ['APP', 'Instore digital', 'DMP (Online, Analytics)', 'Пакеты и POSM', 'Other', 'MIP и Magnit Market', 'М+ поставщики', 'Gross Revenue']
MONTHS = ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя', 'Дек']
def chart_series(w):
    oth = lambda m: dval('Gross Revenue', m, w) - dval('APP', m, w) - dval('Instore digital', m, w) - dval('DMP (Online, Analytics)', m, w)
    return [[dval('APP', m, w) for m in range(12)], [dval('Instore digital', m, w) for m in range(12)], [dval('DMP (Online, Analytics)', m, w) for m in range(12)],
            [oth(m) for m in range(12)]]
C_ = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
def set_cache(cache, values, fmt=None):
    for pt in cache.findall(C_ + 'pt'): cache.remove(pt)
    cache.find(C_ + 'ptCount').set('val', str(len(values)))
    for i, v in enumerate(values):
        if v is None: continue
        pt = etree.SubElement(cache, C_ + 'pt'); pt.set('idx', str(i)); etree.SubElement(pt, C_ + 'v').text = str(v)
def update_workbook(chart, header, rows):
    wbx = openpyxl.load_workbook(io.BytesIO(chart.part.chart_workbook.xlsx_part.blob))
    ws = wbx.worksheets[0]
    for row in ws.iter_rows():
        for c in row: c.value = None
    for j, h in enumerate(header): ws.cell(1, j + 1, h)
    for i, row in enumerate(rows, 2):
        for j, v in enumerate(row): ws.cell(i, j + 1, v)
    bio = io.BytesIO(); wbx.save(bio); chart.part.chart_workbook.update_from_xlsx_blob(bio.getvalue())
def bar_chart(sl, w):
    ch = [sh for sh in sl.shapes if sh.has_chart][0].chart
    cs = ch._chartSpace
    sers = cs.findall('.//' + C_ + 'ser')
    assert [s.find(C_ + 'tx').find('.//' + C_ + 'v').text for s in sers] == ['APP', 'Instore digital', 'DMP', 'Прочее и М+ поставщики', 'label']
    cats = MONTHS[:11] + [' ', 'Дек']
    vals = chart_series(w)
    pos = list(range(11)) + [None, 11]                                       # category -> month (None = gap)
    for k, s in enumerate(sers):
        set_cache(s.find(C_ + 'cat').find('.//' + C_ + 'strCache'), cats)
        if k < 4: series = [None if m is None else round(vals[k][m], 1) for m in pos]
        else: series = [None if m is None else 150 for m in pos]
        set_cache(s.find(C_ + 'val').find('.//' + C_ + 'numCache'), series)
        for dpt in s.findall(C_ + 'dPt'):                                     # forecast look only for December (idx 12)
            if dpt.find(C_ + 'idx').get('val') in ('10', '11'): s.remove(dpt)
        if k == 4:
            for dl in s.find(C_ + 'dLbls').findall(C_ + 'dLbl'):
                i = int(dl.find(C_ + 'idx').get('val')); m = pos[i] if i < len(pos) else None
                rich = dl.find(C_ + 'tx').find(C_ + 'rich'); p_ = rich.find('{http://schemas.openxmlformats.org/drawingml/2006/main}p')
                tmpl = [x for x in s.find(C_ + 'dLbls').findall(C_ + 'dLbl') if x.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}r') is not None][0]
                new_p = copy.deepcopy(tmpl.find(C_ + 'tx').find(C_ + 'rich').find('{http://schemas.openxmlformats.org/drawingml/2006/main}p'))
                if m is None:
                    for r_ in new_p.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}r'): new_p.remove(r_)
                    if new_p.find('{http://schemas.openxmlformats.org/drawingml/2006/main}endParaRPr') is None:
                        etree.SubElement(new_p, '{http://schemas.openxmlformats.org/drawingml/2006/main}endParaRPr')
                else:
                    new_p.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}t').text = num(dval('Gross Revenue', m, w)).strip()
                rich.replace(p_, new_p)
    update_workbook(ch, ['', 'APP', 'Instore digital', 'DMP', 'Прочее и М+ поставщики', 'label'],
                    [[c] + [None if m is None else round(vals[k][m], 1) for k in range(4)] + [None if m is None else 150] for c, m in zip(cats, pos)])
    # forecast separator and caption: one category to the right (category width from the October layout)
    sep = shape(sl, 'Forecast separator'); cap = shape(sl, 'Forecast caption')
    dcat = (cap.left + cap.width / 2 - sep.left) / 1.5
    sep.left = int(sep.left + dcat)
    cap.width = 1000000; cap.left = int(sep.left + dcat - cap.width / 2)
for sn, sl, w in ((7, SL[6], False), (8, SL[7], True)):
    ft, fc = [sh.table for sh in tables(sl)]
    assert [ft.cell(r, 0).text for r in range(1, 11)] == FACT_ROWS and [fc.cell(r, 0).text for r in range(1, 9)] == FC_ROWS
    for c, t in ((1, 'Окт 2026'), (2, 'Ноя 2026'), (4, '11М 2026')): put(ft.cell(0, c), t, sn)
    for c, t in ((1, '11М 2026'), (4, '11+1 2026')): put(fc.cell(0, c), t, sn)
    for r, k in enumerate(FACT_ROWS, 1):
        o, n = dval(k, 9, w), dval(k, NOV, w)
        put(ft.cell(r, 1), num(o), sn); put(ft.cell(r, 2), num(n), sn); put(ft.cell(r, 4), num(S(lambda m: dval(k, m, w), M11)), sn)
        put(ft.cell(r, 5), pct(n, o, sign=True) if abs(o) >= 5 else '-', sn)               # no % on a base below 5 млн
    for r, k in enumerate(FC_ROWS, 1):
        y11, yd = S(lambda m: dval(k, m, w), M11), dval(k, DEC, w)
        bu = S(lambda m: dval(k, m, bu=True), range(12))
        put(fc.cell(r, 1), num(y11), sn); put(fc.cell(r, 2), num(yd), sn); put(fc.cell(r, 4), num(y11 + yd), sn)
        put(fc.cell(r, 5), pct(y11 + yd, bu, sign=True) if bu > 1e-9 else '-', sn)
    set_title(sl, f'Выручка по направлениям Ноябрь ({"с" if w else "без"} не РН AdTech)')
    bar_chart(sl, w)
# ======================= slides 9-10: directions forecast
BIG = ['APP', 'MIP', 'Magnit Market', 'DMP+Analytics', 'DMP+Online', 'Instore digital', 'Instore digital 2.0', 'POSM', 'Other', 'Кроссформатные пакеты',
       'М+ поставщики', 'Gross Revenue']
for sn, sl, w in ((9, SL[8], False), (10, SL[9], True)):
    gbig, gsm = tables(sl)
    bt, st = gbig.table, gsm.table
    assert [bt.cell(r, 0).text for r in range(1, 13)] == BIG
    # Instore digital 2.0 is merged into Instore digital in master v6 (BU and forecast): row removed
    tr = bt._tbl.findall(qn('a:tr'))[7]; h = int(tr.get('h')); bt._tbl.remove(tr); gbig.height = gbig.height - h
    bt = gbig.table
    for c, t in ((1, '10М 2026'), (2, 'Ноя 2026'), (3, '11М 2026'), (4, 'Дек FC'), (6, '11+1 2026')): put(bt.cell(0, c), t, sn)
    rows = [k for k in BIG if k != 'Instore digital 2.0']
    for r, k in enumerate(rows, 1):
        assert bt.cell(r, 0).text == k
        v10, vn, vd = S(lambda m: dval(k, m, w), M10), dval(k, NOV, w), dval(k, DEC, w)
        bu = S(lambda m: dval(k, m, bu=True), range(12)); yr = v10 + vn + vd
        for c, v in ((1, v10), (2, vn), (3, v10 + vn), (4, vd), (6, yr), (7, bu), (8, yr - bu if bu > 1e-9 else yr)): put(bt.cell(r, c), num(v), sn)
        put(bt.cell(r, 9), pct(yr, bu, sign=True) if bu > 1e-9 else '-', sn)
    rl = len(rows) + 1
    assert bt.cell(rl, 0).text in ('Не РН AdTech (вне тотал выручки)', 'в т.ч. не РН AdTech')
    for c, v in ((1, sum(RT[:10])), (2, RT[NOV]), (3, sum(RT[:11])), (4, RT[DEC]), (6, sum(RT))): put(bt.cell(rl, c), num(v), sn)
    for c in (7, 8, 9): put(bt.cell(rl, c), '-', sn)
    assert [st.cell(r, 0).text for r in range(1, 6)] == ['BU', 'Факт / FC', 'в т.ч. без М+ поставщиков', 'FC vs BU', 'vs BU, %']
    for c, t in ((1, 'Окт 2026'), (2, 'Ноя 2026'), (3, 'Дек FC'), (5, '11М 2026'), (6, '11+1 2026')): put(st.cell(0, c), t, sn)
    per = {1: [9], 2: [NOV], 3: [DEC], 5: M11, 6: list(range(12))}
    for c, ms in per.items():
        bu = S(lambda m: PLB['Gross'][m], ms); fa = S(lambda m: dval('Gross Revenue', m, w), ms)
        mp = S(lambda m: dval('М+ поставщики', m, w), ms)
        put(st.cell(1, c), num(bu), sn); put(st.cell(2, c), num(fa), sn); put(st.cell(3, c), num(fa - mp), sn)
        put(st.cell(4, c), num(fa - bu), sn); put(st.cell(5, c), pct(fa, bu, sign=True), sn)
    set_title(sl, 'Выручка по направлениям: прогноз Дек и 2026' + (' (с не РН AdTech)' if w else ''))
# ======================= slides 11-12: PL by month
for sn, sl, w in ((11, SL[10], False), (12, SL[11], True)):
    tb = tables(sl)[0].table
    assert [tb.cell(r, 0).text.strip() for r in range(1, 26)] == [x.strip() for x in LAB56]
    for c, t in ((1, '10М 2026'), (2, 'Ноя 2026'), (3, '11М 2026'), (4, 'Дек FC'), (6, '11+1 2026')): put(tb.cell(0, c), t, sn)
    for r, k in enumerate(ROWS_SD, 1):
        mv = [SD[k]['mon'][m] + (rk(k)[m] if w else 0) for m in range(12)]
        v10, vn, vd, bu = sum(mv[:10]), mv[NOV], mv[DEC], SD[k]['BU']; yr = sum(mv)
        for c, v in ((1, v10), (2, vn), (3, v10 + vn), (4, vd), (6, yr), (7, bu), (8, yr - bu)): put(tb.cell(r, c), num(v), sn)
        put(tb.cell(r, 9), pct(yr, bu), sn)
    set_title(sl, 'Дек FC 2026 MAGNIT ADS: PL по месяцам' + (' (с не РН AdTech)' if w else ''))
# ======================= slides 13-14: revenue overview chart and comments
for sn, sl, w in ((13, SL[12], False), (14, SL[13], True)):
    ch = [sh for sh in sl.shapes if sh.has_chart][0].chart; cs = ch._chartSpace
    sers = cs.findall('.//' + C_ + 'ser')
    assert [s.find(C_ + 'tx').find('.//' + C_ + 'v').text for s in sers] == ['Факт 2026', 'Прогноз 2026', 'Бюджет 2026']
    g = [round(PL['Gross'][m] + (RT[m] if w else 0)) for m in range(12)]; bu = [round(PLB['Gross'][m]) for m in range(12)]
    fact = g[:11] + [None]; fc = [None] * 10 + [g[10], g[11]]
    for s, vals in zip(sers, (fact, fc, bu)): set_cache(s.find(C_ + 'val').find('.//' + C_ + 'numCache'), vals)
    for dl in sers[1].find(C_ + 'dLbls').findall(C_ + 'dLbl'):              # no second label on the joint point (now November)
        if dl.find(C_ + 'idx').get('val') == '9': dl.find(C_ + 'idx').set('val', '10')
    update_workbook(ch, ['', 'Факт 2026', 'Прогноз 2026', 'Бюджет 2026'], [[str(m + 1), fact[m], fc[m], bu[m]] for m in range(12)])
    box = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.startswith('Комментарии')][0]
    P_ = box.text_frame.paragraphs
    yr = lambda k: SD[k]['FY'] + (sum(rk(k)) if w else 0)
    tot = yr('Gross Revenue') - SD['Gross Revenue']['BU']
    ecom = yr('E-comm Revenue') - SD['E-comm Revenue']['BU'] - 3930.0
    nec = yr('Non-E-comm Revenue') - SD['Non-E-comm Revenue']['BU']
    assert abs(SD['Еком/Поставщики/База']['FY'] - 3930.0) < 1e-6 and abs(3930.0 + ecom + nec - tot) < 1e-6
    para_text(P_[3], f'Перевыполнение бюджетного таргета в 2026 г. на {num(tot).strip()} млн руб. (факт 11М + прогноз), за счет:')
    para_text(P_[5], (f'Роста E-com выручки сверх бюджета без учета FT ({num(ecom).strip()} млн руб.)' if ecom >= 0 else
                      f'Снижения E-com выручки к бюджету без учета FT ({plain(ecom)} млн руб.)'))
    para_text(P_[6], f'Роста продаж non-Ecom инвентаря ({num(nec).strip()} млн руб.)')
    para_text(P_[7], (f'В т.ч. доход, промаркированный не РН AdTech: {num(sum(RT)).strip()} млн руб.' if w else
                      f'Доход промаркированный не РН AdTech ({num(sum(RT)).strip()} млн руб.) в выручку не входит'))
# ======================= language, properties
for sl in p.slides:
    for sh in sl.shapes:
        tfs = [c.text_frame for row in sh.table.rows for c in row.cells] if sh.has_table else ([sh.text_frame] if sh.has_text_frame else [])
        for tf in tfs:
            for pa in tf.paragraphs:
                for ru in pa.runs:
                    if ru.text.strip(): ru._r.get_or_add_rPr().set('lang', lang(ru.text))
p.core_properties.author = ''; p.core_properties.last_modified_by = ''
p.save(OUT)
for sn, (cm, lines) in ((5, CM5), (6, CM6)):
    print(f'--- slide {sn} comments (lines {sum(lines[2:21])})')
    for k, v in cm.items(): print(' ', k, v)
print('changed cells / texts:', len(log))
print('saved', OUT)
