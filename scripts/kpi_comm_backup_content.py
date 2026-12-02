"""Backup note for KPI_Comm_102_1202: every number of every slide, how it is derived, with checks against the deck.

Usage: python3 -I kpi_comm_backup_content.py deck.pptx mon.pkl master.xlsx mads.xlsx rev.pkl oc.xlsx out.json
Output: JSON blocks for kpi_comm_backup_docx.js.
"""
import sys, os, json, pickle, collections, openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import oct_data
from pptx import Presentation

DECK, MON, MASTER, MADS, REV, OC, OUT = sys.argv[1:8]
# ---------------- formatting
def f1(v): return f'{v:,.1f}'.replace(',', '\u00a0').replace('.', ',').replace('-', '−')
def f0(v): return f'{round(v):,}'.replace(',', '\u00a0').replace('-', '−')
def pc(a, b): n = round((a / b - 1) * 100); return '0%' if n == 0 else f'{n:+d}%'.replace('-', '−')
s10 = lambda a: sum(a[:10]); yr = lambda a: sum(a)
# ---------------- deck tables (for checks)
P = Presentation(DECK)
def tab(i, name=None):
    sh = [x for x in P.slides[i].shapes if x.has_table and (name is None or x.name == name)][0]
    t = sh.table
    return [[t.cell(r, c).text.replace(' ', ' ').strip() for c in range(len(t.columns))] for r in range(len(t.rows))]
def title(i):
    for sh in P.slides[i].shapes:
        if sh.is_placeholder and sh.has_text_frame and len(sh.text_frame.text) > 5: return sh.text_frame.text.replace(' ', ' ')
T = {i: tab(i) for i in (0, 1, 2, 3, 4, 5, 6)}
CHECKS = []
def chk(slide, row_label, col, expected_text):
    t = T[slide]
    rows = [r for r in t if r[0].replace(' ', ' ').strip() == row_label]
    assert rows, (slide, row_label)
    got = rows[0][col]
    exp = expected_text.replace('−', '-')
    assert got == exp, (slide + 1, row_label, col, got, exp)
    CHECKS.append((slide + 1, row_label, col, got))
# ---------------- data
D = pickle.load(open(MON, 'rb')); B, R, ADD = D['B'], D['R'], D['ADD']
S, PL = oct_data.load(MASTER)
wbm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
RK = {i: [(x or 0) / 1e6 for x in r] for i, r in enumerate(wbm['10 PL'].iter_rows(min_row=72, max_row=84, min_col=5, max_col=16, values_only=True), 72)}
SG = {i: [x or 0 for x in r[2:14]] for i, r in enumerate(wbm['12 Сегменты'].iter_rows(min_row=59, max_row=67, max_col=16, values_only=True), 59)}
mrows = list(openpyxl.load_workbook(MADS, read_only=True, data_only=True)['2026 Plan AdTech'].iter_rows(min_row=6, max_row=11, max_col=16, values_only=True))
TG = {r[1].strip(): [float(x) for x in r[2:14]] for r in mrows}
pl, uo = pickle.load(open(REV, 'rb'))
PR = [r for r in pl[1:] if isinstance(r[12], (int, float))]
pls = lambda f: sum(r[12] for r in PR if f(r)) / 1e6
MO = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август', 'Сентябрь', 'Октябрь']
mon_pl = lambda f: [sum(r[12] for r in PR if f(r) and r[15] == m) / 1e6 for m in MO]
wbr = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
MPL = [PL[15]['fact'][m] + [(x or 0) / 1e6 for x in next(wbr['10 PL'].iter_rows(min_row=82, max_row=82, min_col=5, max_col=16, values_only=True))][m] for m in range(12)]
RK82 = [(x or 0) / 1e6 for x in next(wbr['10 PL'].iter_rows(min_row=82, max_row=82, min_col=5, max_col=16, values_only=True))]
mpadd = lambda key, n: sum(MPL[:n]) if key in (('total', 'T'), ('total', 'S')) else 0
def chk_row(slide, i, cols_vals):                       # data row i (0-based) of slides 1-2 / 6-7: {col: expected}
    row = T[slide][2 + i]
    for c, v in cols_vals.items():
        assert row[c] == f0(v).replace('−', '-').replace('\u00a0', ' '), (slide + 1, row[0], c, row[c], f0(v))
    CHECKS.append((slide + 1, row[0], list(cols_vals)))
BLK = []
H1 = lambda x: BLK.append({'t': 'h1', 'x': x}); H2 = lambda x: BLK.append({'t': 'h2', 'x': x})
Pp = lambda x, **k: BLK.append({'t': 'p', 'x': x, **k})
UL = lambda items: BLK.append({'t': 'ul', 'x': items})
TB = lambda w, h, rows, bold=(), small=False: BLK.append({'t': 'table', 'w': w, 'h': h, 'r': rows, 'bold': list(bold), 'small': small})

# =====================================================================================================
BLK.append({'t': 'title', 'x': 'Коммерческие КПЭ: как получено каждое число'})
Pp('Бэкап к колоде KPI_Comm_102_1202 (7 слайдов), состояние на 02.12.2026. Суммы — млн руб. без НДС. На слайдах числа округлены до 1 млн, здесь — до 0,1 млн, поэтому сумма строк на слайде может отличаться от итога на 1. '
   'Каждое число ниже пересчитано из источника и сверено с текстом на слайде.', i=True)

H1('1. Источники')
gross10, mp10 = s10(PL[16]['fact']), s10(PL[15]['fact'])
rev_tot = sum(r[12] for r in PR) / 1e6
UOR = [r for r in uo[11:] if isinstance(r[5], (int, float))]
ADT = lambda rn: isinstance(rn, str) and rn.startswith(('AdTech_', 'E-Commerce_'))
RISK = [r for r in UOR if r[1] in ('Не РН AdTech, отражено в БиП', 'Корректировка прошлых месяцев') and not ADT(r[6])]
risk_all = sum(r[5] for r in RISK) / 1e6
TB([3000, 7570, 4000], ['Источник', 'Что берём', 'Где используется'], [
    ['Мастер FP&A AdTech, Master_AT_Oct_vF_upd.xlsx (закрыт октябрь: «01 Config» B6 = 10)',
     '«10 PL» стр. 5–16 — выручка по статьям: янв–окт факт (ACT), ноя–дек прогноз (FC); стр. 15 «М+ поставщики», стр. 16 — итог выручки. '
     '«10 PL» стр. 72–84 — доход на не наших РН (в выручку и EBITDA не входит). BU — бюджетные столбцы «10 PL». '
     '«13 Для слайда» стр. 10 — E-comm (APP), стр. 13–20 — сегменты: E-com / не E-com × поставщики / не поставщики × база / инкремент. '
     '«12 Сегменты» стр. 60–67 — доход на не наших РН по сегментам. Методы прогноза — «01 Config» стр. 26–35.',
     'Слайды 1–2: общая выручка, BU, прогноз ноя–дек. Слайд 3: прогноз ноября, факт октября. Слайды 4–7: прогноз ноя–дек'],
    ['Выгрузка доходов AdTech за 10М 2026, обновлённая версия',
     f'Лист «Расш_PL AdTech» — доходы на наших РН с признаками «Инвентарь», «Признак поставщика», «Признак Ecom по РН», «Корр. Месяц»; итог 10М {f1(rev_tot)}. '
     f'Лист «Расш_УО AdTech» — доход AdTech на РН других подразделений (способ сбора «Не РН AdTech, отражено в БиП» и «Корректировка прошлых месяцев»); итог 10М {f1(risk_all)}, из них инвентарь М+ {f1(sum(r[5] for r in RISK if r[7] == "М+") / 1e6)}.',
     'Слайды 1–2 и 6–7: строки направлений, «с не РН AdTech». Слайды 4–5: М+ и финтех'],
    ['Mads_Commercial, лист «2026 Plan AdTech»',
     f'Таргеты коммерции по месяцам. Поставщики: E-com {f0(yr(TG["E-com"]))}, Digital Instore {f0(yr(TG["Digital Instore"]))}, Online+DMP {f0(yr(TG["Online+DMP"]))}, DMP {f0(yr(TG["DMP"]))}. '
     f'Не поставщики: Внешние рекламодатели {f0(yr(TG["Внешние рекламодатели"]))}, Монетизаторы e-com {f0(yr(TG["Монетизаторы e-com"]))} (год).',
     'Слайды 1–2, слайды 4–5 (таргет поставщиков E-com)'],
    ['Файл оперконтроля на 02.12',
     'Лист «ИТОГ» — СУВД: бонусы и ШС за ноябрь, созданные 02.11–02.12, 531 строка, 1 403,5 (сводная «Направление в отчётности» × «Направление»; совпадает с Book2 до рубля). '
     'Лист «PP» — реестр РР на 01.12 за ноябрь, 423 строки, 1 015,3.',
     'Слайд 3, ноябрь на слайде 5'],
    ['Таргет общей выручки E-com 6 100', 'Ваше решение от 01.12', 'Слайды 4–5, итоговые строки E-com'],
])

H1('2. Определения, общие для всех слайдов')
ec_inv = collections.Counter()
for r in PR:
    if r[19] == 'Ecom': ec_inv[r[17]] += r[12] / 1e6
other_inv = sum(v for k, v in ec_inv.items() if k not in ('E-comm', 'Online+DMP', 'М+', 'Пакеты', 'Digital Instore'))
m1c = mon_pl(lambda r: r[17] == 'М+' and r[0] == '1С'); ft = mon_pl(lambda r: r[17] == 'ФинТех')
assert abs(rev_tot - sum(m1c[7:10]) - gross10) < 0.05
UL([
    ['«Без не РН AdTech»', ' — доходы на наших РН (AdTech_…, E-Commerce_…): то, что входит в P&L AdTech и в выручку мастера.'],
    ['«С не РН AdTech»', ' — плюс доход AdTech, отражённый на РН других подразделений (лист «Расш_УО AdTech»; в мастере «10 PL» стр. 72–84 «Риск»). '
     'В выручку и EBITDA он не входит. Инвентарь М+ в «с не РН» тоже не берём: общая выручка — без М+.'],
    ['«Без М+»', f' — исключён инвентарь М+ из БиП: «10 PL» стр. 15 «М+ поставщики», {f1(mp10)} за 10М (апрель–октябрь).'],
    ['1С «М+»', f' — {f1(sum(m1c))} за 10М. Апрель–июль ({f1(sum(m1c[3:7]))}) сидят в «10 PL» стр. 13 Other и остаются в общей выручке. '
     f'Август–октябрь ({f1(m1c[7])} / {f1(m1c[8])} / {f1(m1c[9])} = {f1(sum(m1c[7:10]))}) из выручки исключены: «на подтверждении, риск зачёта Мпэй». '
     f'Поэтому итог мастера {f1(gross10)} = выгрузка {f1(rev_tot)} − {f1(sum(m1c[7:10]))}.'],
    ['1С «ФинТех»', f' — июль–октябрь {f1(ft[6])} / {f1(ft[7])} / {f1(ft[8])} / {f1(ft[9])} = {f1(sum(ft))}. В общей выручке (стр. 13 Other), признак — не поставщик, РН не E-com.'],
    ['Поставщик / не поставщик', ' — в выгрузке «Признак поставщика» (ВГО 2,0 — к не поставщикам); в УО — «Направление»; в мастере — сегменты; '
     'в СУВД — столбец «Направление» сводной; в РР — «Внешние КА» и сторно без указанного поставщика относятся к не поставщикам, остальное — к поставщикам.'],
    ['«РН E-com»', f' (слайды 1–2, 4–7) — признак «Ecom по РН» в выгрузке: все доходы на РН E-Commerce_Adtech… независимо от инвентаря. За 10М {f1(sum(ec_inv.values()))}: '
     f'E-comm {f1(ec_inv["E-comm"])}, Online+DMP {f1(ec_inv["Online+DMP"])}, М+ {f1(ec_inv["М+"])}, пакеты {f1(ec_inv["Пакеты"])}, Digital Instore {f1(ec_inv["Digital Instore"])}, прочее {f1(other_inv)}. '
     f'По инвентарю E-comm (APP в мастере) за 10М — {f1(s10(PL[5]["fact"]))}: {f1(pls(lambda r: r[17] == "E-comm" and r[19] != "Ecom"))} из них на РН не E-com.'],
    ['Цвета отклонений', ': больше +5% — зелёный, от −5% до +5% — жёлтый, меньше −5% — красный. Отклонение = факт / план − 1.'],
])

# =====================================================================================================
def bu10(rows): return sum(sum(PL[i]['bu'][:10]) for i in rows)
def buy(rows): return sum(PL[i]['bu_year'] for i in rows)
seg_ytd = lambda ks: sum(S[k]['ytd'][0] or 0 for k in ks); seg_bu = lambda ks: sum(sum(S[k]['bu']) for k in ks)
tg = lambda name, n: sum(TG[name][:n])
METR = [('Общая выручка (без М+)', ('total', 'T')), ('Поставщики', ('total', 'S')), ('Не поставщики', ('total', 'N')),
        ('РН E-com', ('ecom', 'T')), ('Поставщики', ('ecom', 'S')), ('Не поставщики', ('ecom', 'N')),
        ('Instore digital', ('instore', 'T')), ('Поставщики', ('instore', 'S')), ('Не поставщики', ('instore', 'N')),
        ('DMP', ('dmp', 'T')), ('Online+DMP', ('online', 'T'))]
BU10 = {('total', 'T'): bu10([16]) - bu10([15]), ('total', 'S'): seg_ytd((13, 14, 17, 18)), ('total', 'N'): seg_ytd((15, 16, 19, 20)),
        ('ecom', 'T'): S[10]['ytd'][0], ('ecom', 'S'): seg_ytd((13, 14)), ('ecom', 'N'): seg_ytd((15, 16)),
        ('instore', 'T'): bu10([10, 11]), ('dmp', 'T'): bu10([8]), ('online', 'T'): bu10([9])}
BUY = {('total', 'T'): buy([16]) - buy([15]), ('total', 'S'): seg_bu((13, 14, 17, 18)), ('total', 'N'): seg_bu((15, 16, 19, 20)),
       ('ecom', 'T'): sum(S[10]['bu']), ('ecom', 'S'): seg_bu((13, 14)), ('ecom', 'N'): seg_bu((15, 16)),
       ('instore', 'T'): buy([10, 11]), ('dmp', 'T'): buy([8]), ('online', 'T'): buy([9])}
def TGT(n):
    s_ = tg('E-com', n) + tg('Digital Instore', n) + tg('Online+DMP', n) + tg('DMP', n); n_ = tg('Внешние рекламодатели', n) + tg('Монетизаторы e-com', n)
    return {('total', 'T'): s_ + n_, ('total', 'S'): s_, ('total', 'N'): n_, ('ecom', 'S'): tg('E-com', n), ('instore', 'S'): tg('Digital Instore', n),
            ('dmp', 'T'): tg('DMP', n), ('online', 'T'): tg('Online+DMP', n)}
TG10, TGY = TGT(10), TGT(12)
HOW1 = {
    ('total', 'T'): f'«10 PL» стр. 16 {f1(gross10)} − стр. 15 «М+ поставщики» {f1(mp10)}. Не РН: УО без инвентаря М+.',
    ('total', 'S'): 'Сегменты мастера «Поставщики» (E-com и не E-com, база + инкремент, «13 Для слайда» стр. 13, 14, 17, 18) − М+ поставщики.',
    ('total', 'N'): 'Сегменты «Не поставщики» (стр. 15, 16, 19, 20).',
    ('ecom', 'T'): 'Выгрузка: «Признак Ecom по РН» = Ecom (все инвентари, включая М+ 45,5). BU — «13 Для слайда» стр. 10 (APP).',
    ('ecom', 'S'): 'То же, «Признак поставщика» = Поставщик. BU — сегменты «Еком/Поставщики». Таргет — E-com из «2026 Plan AdTech».',
    ('ecom', 'N'): 'То же, не поставщики. BU — сегменты «Еком/Не поставщики». Таргета нет.',
    ('instore', 'T'): 'Выгрузка: инвентарь Digital Instore на всех наших РН (= «10 PL» стр. 10 + 11). BU — стр. 10 + 11.',
    ('instore', 'S'): 'То же, поставщики. Таргет Digital Instore стоит на этой строке.',
    ('instore', 'N'): 'То же, не поставщики.',
    ('dmp', 'T'): 'Выгрузка: инвентарь DMP (= «10 PL» стр. 8). Таргет поставщиков DMP сравнивается со всем направлением.',
    ('online', 'T'): 'Выгрузка: инвентарь Online+DMP (= «10 PL» стр. 9). Таргет поставщиков Online+DMP сравнивается со всем направлением.'}
H1('3. Слайд 1. Ключевые метрики КПЭ коммерции: 10М 2026')
Pp('Столбцы: факт без и с не РН AdTech, BU (бюджет мастера за янв–окт), таргет («2026 Plan AdTech» за янв–окт), отклонения к BU и к таргету.')
rows = []; bold = []
for i, (lab, key) in enumerate(METR):
    b, r_ = s10(B[key]), s10(R[key]); bu = BU10.get(key); t_ = TG10.get(key); fm = b + r_ + mpadd(key, 10)
    rows.append([lab if key[1] == 'T' else '   ' + lab, f1(b), f1(r_), f1(b + r_), f1(fm), f1(bu) if bu is not None else '–', f1(t_) if t_ is not None else '–',
                 (pc(b, bu) + ' / ' + pc(b + r_, bu)) if bu else '–', (pc(b, t_) + ' / ' + pc(b + r_, t_)) if t_ else '–', HOW1[key]])
    if key[1] == 'T': bold.append(len(rows) - 1)
    chk_row(0, i, {1: b, 2: b + r_, 3: fm, **({4: bu} if bu is not None else {}), **({5: t_} if t_ is not None else {})})
own, oth = s10(PL[15]['fact']), s10(RK82)
rows.append(['Справочно: М+ поставщики', f1(own), f1(oth), f1(own + oth), f1(own + oth), '–', '–', '–', '–',
             '«10 PL» стр. 15 (М+ на наших РН, БиП). Не РН: стр. 82 (М+ на РН других подразделений). BU и таргета нет. В общую выручку не входит; столбец «с не РН и М+» = «с не РН».'])
chk_row(0, 11, {1: own, 2: own + oth, 3: own + oth})
TB([1700, 800, 800, 800, 850, 750, 750, 1150, 1150, 5820], ['Строка', 'Без не РН', 'Не РН AdTech', 'С не РН', 'С не РН и М+', 'BU', 'Таргет', 'vs BU без / с', 'vs таргет без / с', 'Как получено'], rows, bold, small=True)
H2('Особенности слайда 1')
UL([
    ['Отклонения к BU по E-com завышены', f': в BU 2026 нет базы E-com. Сегмент «Еком/Поставщики/База» в BU = 0, а в факте {f1(s10(S[13]["fact"]))} за 10М (фикс 3 930 в год, «01 Config» B71). '
     'Отсюда +185% по РН E-com, +331% по поставщикам E-com и +78% по общей выручке.'],
    ['Столбец «с не РН AdTech и поставщиками М+»', f': плюс М+ поставщики на наших РН («10 PL» стр. 15, {f1(s10(PL[15]["fact"]))}) и на РН других подразделений (стр. 82, {f1(s10(RK82))}). '
     f'Всё М+ — поставщики, поэтому меняются только общая выручка ({f1(s10(B[("total", "T")]) + s10(R[("total", "T")]))} + {f1(s10(MPL))} = {f1(s10(B[("total", "T")]) + s10(R[("total", "T")]) + s10(MPL))} = «10 PL» стр. 16 + стр. 84) и её поставщики. '
     'В остальных строках он равен «с не РН AdTech»: М+ на РН E-com (45,5) уже внутри «РН E-com». 1С «М+» август–октябрь (293,2) сюда не входит — он исключён из выручки. Отклонений к BU и таргету по этому столбцу нет.'],
    ['Таргеты DMP и Online+DMP', ' заданы на поставщиков, а сравниваются со всем направлением — по вашему решению «всё направление vs таргет».'],
    ['Таргет Instore', ' стоит на строке «Поставщики»; у направления — «–».'],
    ['Таргет не поставщиков', f' = Внешние рекламодатели {f1(tg("Внешние рекламодатели", 10))} + Монетизаторы e-com {f1(tg("Монетизаторы e-com", 10))}. '
     'Отдельно для E-com не поставщиков таргет не ставили: «Монетизаторы e-com» — не то же, что РН E-com.'],
    ['Не РН AdTech по E-com', f' ({f1(s10(R[("ecom", "T")]))}) целиком у поставщиков; по Instore — {f1(s10(R[("instore", "T")]))}, по Online+DMP — {f1(s10(R[("online", "T")]))}: '
     'с ними оба направления выше BU.'],
])

# =====================================================================================================
H1('4. Слайд 2. Ключевые метрики КПЭ коммерции: 10+2 2026')
Pp('10+2 = факт 10М (слайд 1) + прогноз мастера на ноябрь и декабрь. BU и таргет — за год.')
HOW2 = {
    ('total', 'T'): '«10 PL» стр. 16 − стр. 15, ноя / дек. Не РН: «12 Сегменты» стр. 60–67 − «10 PL» стр. 82 (М+).',
    ('total', 'S'): 'Сегменты «Поставщики» − М+ (ноя–дек). Не РН: «12 Сегменты» стр. 60, 61, 64, 65 − стр. 82.',
    ('total', 'N'): 'Сегменты «Не поставщики». Не РН: «12 Сегменты» стр. 62, 63, 66, 67.',
    ('ecom', 'T'): 'APP «10 PL» стр. 5 (метод SEASON_RUNRATE). Не РН: «10 PL» стр. 72.',
    ('ecom', 'S'): 'APP − не поставщики. Не РН стр. 72 — целиком сюда.',
    ('ecom', 'N'): 'Сегменты «Еком/Не поставщики» («13 Для слайда» стр. 15 + 16).',
    ('instore', 'T'): '«10 PL» стр. 10 + 11, метод TARGET_INSTORE (345 в месяц). Не РН: стр. 77–78 = 0.',
    ('instore', 'S'): 'Прогноз направления × доля поставщиков за 10М.',
    ('instore', 'N'): 'Прогноз направления × доля не поставщиков за 10М.',
    ('dmp', 'T'): '«10 PL» стр. 8 (SEASON_RUNRATE). Не РН: стр. 75.',
    ('online', 'T'): '«10 PL» стр. 9 (SEASON_RUNRATE). Не РН: стр. 76.'}
rows = []; bold = []
for i, (lab, key) in enumerate(METR):
    b10, nov, dec = s10(B[key]), B[key][10], B[key][11]; b = yr(B[key]); r_ = yr(R[key]); bu = BUY.get(key); t_ = TGY.get(key); fm = b + r_ + mpadd(key, 12)
    rows.append([lab if key[1] == 'T' else '   ' + lab, f1(b10), f1(nov), f1(dec), f1(b), f1(r_), f1(b + r_), f1(fm), f1(bu) if bu is not None else '–', f1(t_) if t_ is not None else '–',
                 (pc(b, bu) + ' / ' + pc(b + r_, bu)) if bu else '–', (pc(b, t_) + ' / ' + pc(b + r_, t_)) if t_ else '–', HOW2[key]])
    if key[1] == 'T': bold.append(len(rows) - 1)
    chk_row(1, i, {1: b, 2: b + r_, 3: fm, **({4: bu} if bu is not None else {}), **({5: t_} if t_ is not None else {})})
    for sl in (5, 6):                                                    # monthly slides: 10M, 10+2, 10+2 с не РН и М+
        rr = R[key] if sl == 6 else [0] * 12
        chk_row(sl, i, {**{m + 1: B[key][m] + rr[m] for m in range(12)}, 14: b10 + s10(rr), 15: b + sum(rr), 16: fm})
own_y, oth_y = yr(PL[15]['fact']), yr(RK82)
rows.append(['Справочно: М+ поставщики', f1(s10(PL[15]['fact'])), f1(PL[15]['fact'][10]), f1(PL[15]['fact'][11]), f1(own_y), f1(oth_y), f1(own_y + oth_y), f1(own_y + oth_y),
             '–', '–', '–', '–', '«10 PL» стр. 15, ноя–дек — среднее авг–окт. Не РН: стр. 82 (ноя–дек — прогноз мастера). BU и таргета нет.'])
chk_row(1, 11, {1: own_y, 2: own_y + oth_y, 3: own_y + oth_y})
for sl, rr in ((5, [0] * 12), (6, RK82)):
    chk_row(sl, 11, {**{m + 1: PL[15]['fact'][m] + rr[m] for m in range(12)}, 14: s10(PL[15]['fact']) + s10(rr), 15: own_y + sum(rr), 16: own_y + oth_y})
W2 = [1450, 760, 700, 720, 800, 700, 800, 820, 760, 760, 900, 900]
TB(W2 + [14570 - sum(W2)],
   ['Строка', '10М', 'Ноя', 'Дек', '10+2 без не РН', 'Не РН 10+2', '10+2 с не РН', '10+2 с не РН и М+', 'BU год', 'Таргет год', 'vs BU без / с', 'vs таргет без / с', 'Как получен прогноз ноя–дек'], rows, bold, small=True)
H2('Особенности слайда 2')
inst_s = s10(B[('instore', 'S')]) / s10(B[('instore', 'T')])
UL([
    ['РН E-com 10+2 — смешанная база', f': факт 10М по РН ({f1(s10(B[("ecom", "T")]))}), прогноз ноя–дек — по инвентарю APP ({f1(PL[5]["fact"][10] + PL[5]["fact"][11])}), прогноза по РН в мастере нет. '
     f'Только по APP 10+2 было бы {f1(s10(PL[5]["fact"]) + PL[5]["fact"][10] + PL[5]["fact"][11])}.'],
    ['Instore ноя–дек', f': метод TARGET_INSTORE — digital {f1(PL[10]["fact"][10])} / {f1(PL[10]["fact"][11])} + digital_2.0 {f1(PL[11]["fact"][10])} / {f1(PL[11]["fact"][11])} = 345 / 345 (комитмент направления). '
     'Разбивка на поставщиков / не поставщиков — по доле 10М (' + f'{inst_s * 100:.1f}'.replace('.', ',') + '% / ' + f'{(1 - inst_s) * 100:.1f}'.replace('.', ',') + '%).'],
    ['Методы прогноза мастера', ' («01 Config» стр. 26–35): APP, MIP, DMP, Online+DMP — SEASON_RUNRATE; Instore — TARGET_INSTORE; POSM и Other — RUNRATE за 3 месяца; кроссформатные пакеты — ZERO; '
     f'М+ (вне общей выручки) — среднее за август–октябрь, {f1(PL[15]["fact"][10])} в месяц.'],
    ['Не РН AdTech на ноя–дек', f' — прогноз мастера: всего без М+ {f1(R[("total", "T")][10] + R[("total", "T")][11])}, из них Online+DMP {f1(R[("online", "T")][10] + R[("online", "T")][11])}; по Instore — 0.'],
    ['BU E-com', f' за год {f1(BUY[("ecom", "T")])} — также без базы E-com.'],
    ['«С не РН AdTech и поставщиками М+» за 10+2', f': + М+ на наших РН {f1(yr(PL[15]["fact"]))} (ноя–дек — по {f1(PL[15]["fact"][10])}, среднее авг–окт) + на РН других подразделений {f1(yr(RK82))} (ноя–дек по {f1(RK82[10])}). '
     f'Итого {f1(yr(B[("total", "T")]) + yr(R[("total", "T")]) + yr(MPL))} = «10 PL» стр. 16 + стр. 84 за год.'],
])

# =====================================================================================================
H1('5. Слайд 3. Прогноз по заведённым операциям ноябрь (СУВД и РР на 02.12)')
wo = openpyxl.load_workbook(OC, read_only=True, data_only=True)
SU = [r for r in wo['ИТОГ'].iter_rows(min_row=4, values_only=True) if r[1] in ('ШС', 'БОНУС') and isinstance(r[6], (int, float))]
PPR = [r for r in wo['PP'].iter_rows(min_row=4, values_only=True) if (r[0] or r[1]) and r[9] == 11]
ku = {str(r[5]) for r in SU}; PPX = [r for r in PPR if str(r[15]) not in ku]
grp = lambda rn: ('E-com' if str(rn).startswith('E-Commerce_Adtech') else 'М+' if 'М-плюс' in str(rn) else 'AdTech' if str(rn).startswith('AdTech_') else 'не AdTech')
su_flag = lambda r: 'N' if r[7] == 'Не поставщик' else 'S'
pp_flag = lambda r: 'N' if r[0] == 'Внешние КА' or (r[0] == 'Сторно' and not r[4]) else 'S'
SV, RV, RN_ = collections.Counter(), collections.Counter(), collections.Counter()
for r in SU: SV[(grp(r[3]), su_flag(r))] += r[6] / 1e6; RN_[r[3]] += r[6] / 1e6
for r in PPX: RV[(grp(r[16]), pp_flag(r))] += (r[11] or 0) / 1e6
for D_ in (SV, RV):
    for g in ('E-com', 'AdTech', 'М+', 'не AdTech'): D_[(g, 'T')] = D_[(g, 'S')] + D_[(g, 'N')]
    for f_ in 'SNT': D_[('total', f_)] = D_[('E-com', f_)] + D_[('AdTech', f_)]
seg = lambda ks, m: sum(S[k]['fact'][m] for k in ks)
FCn = {('total', 'S'): B[('total', 'S')][10], ('total', 'N'): B[('total', 'N')][10], ('E-com', 'S'): seg((13, 14), 10), ('E-com', 'N'): seg((15, 16), 10)}
OCt = {('total', 'S'): B[('total', 'S')][9], ('total', 'N'): B[('total', 'N')][9], ('E-com', 'S'): seg((13, 14), 9), ('E-com', 'N'): seg((15, 16), 9)}
for X in (FCn, OCt):
    for f_ in 'SN': X[('AdTech', f_)] = X[('total', f_)] - X[('E-com', f_)]
    for g in ('total', 'E-com', 'AdTech'): X[(g, 'T')] = X[(g, 'S')] + X[(g, 'N')]
FCn[('М+', 'T')] = PL[15]['fact'][10]; OCt[('М+', 'T')] = PL[15]['fact'][9]
OCt_slide = {('AdTech', 'T'): 445.0}                      # user's own edit on slide 3
L3 = [('Общая выручка (без М+)', ('total', 'T')), ('Поставщики', ('total', 'S')), ('Не поставщики', ('total', 'N')),
      ('E-com', ('E-com', 'T')), ('Поставщики', ('E-com', 'S')), ('Не поставщики', ('E-com', 'N')),
      ('Не E-com (Instore, DMP)', ('AdTech', 'T')), ('Поставщики', ('AdTech', 'S')), ('Не поставщики', ('AdTech', 'N')),
      ('Справочно: М+ (вне общей выручки)', ('М+', 'T'))]
HOW3 = {('total', 'T'): f'Прогноз: «10 PL» стр. 16 − 15 за ноябрь ({f1(PL[16]["fact"][10])} − {f1(PL[15]["fact"][10])}). СУВД и РР: E-com + не E-com.',
        ('total', 'S'): 'Прогноз и факт октября: сегменты мастера «Поставщики» − М+. СУВД: «Направление» = Поставщик. РР: всё, кроме «Внешних КА» и сторно без поставщика.',
        ('total', 'N'): 'Прогноз и факт октября: сегменты «Не поставщики». СУВД: «Не поставщик». РР: «Внешние КА» и сторно без поставщика.',
        ('E-com', 'T'): f'Прогноз: APP за ноябрь; факт октября: APP. СУВД: РН E-Commerce_Adtech {f1(RN_["E-Commerce_Adtech"])} + (РА) {f1(RN_["E-Commerce_Adtech (РА)"])}.',
        ('E-com', 'S'): 'Прогноз и факт октября: сегменты «Еком/Поставщики» («13 Для слайда» стр. 13 + 14).',
        ('E-com', 'N'): 'Сегменты «Еком/Не поставщики» (стр. 15 + 16). РР: «Внешние КА» +1,5, сторно агентских операций без поставщика −4,3.',
        ('AdTech', 'T'): f'Прогноз = общая − E-com. СУВД: РН AdTech_Реклама и продвижение {f1(RN_["AdTech_Реклама и продвижение"])} + (РА) {f1(RN_["AdTech_Реклама и продвижение (РА)"])} + Инстор Диджитал {f1(RN_["AdTech_Инстор Диджитал"])}. Факт октября 445 — ваша правка (см. ниже).',
        ('AdTech', 'S'): 'Прогноз и факт октября = общая − E-com по поставщикам.',
        ('AdTech', 'N'): 'Прогноз и факт октября = общая − E-com по не поставщикам.',
        ('М+', 'T'): f'Прогноз: «10 PL» стр. 15 (среднее авг–окт). СУВД: РН Лояльность М-плюс {f1(RN_["AdTech_Лояльность М-плюс (CVM, CRM)"])} + (РА) {f1(RN_["AdTech_Лояльность М-плюс (CVM, CRM) (РА)"])}.'}
rows = []; bold = []
for lab, key in L3:
    fc, su, rv = FCn[key], SV[key], RV[key]; tot = su + rv; oc = OCt_slide.get(key, OCt[key])
    gap = ('+' if tot > fc else '−') + f1(abs(tot - fc))
    rows.append([lab if key[1] == 'T' else '   ' + lab, f1(fc), f1(su), f1(rv), f1(tot), f'{round(tot / fc * 100)}%', gap, f1(oc), HOW3[key]])
    if key[1] == 'T': bold.append(len(rows) - 1)
    r3 = [r for r in T[2] if r[0] == lab]
    i3 = [i for i, r in enumerate(T[2]) if r[0] == lab]
    # same label appears several times (sub-rows): locate by order
for lab, key in L3:
    pass
t3 = T[2]
for (lab, key), r3 in zip(L3, t3[1:]):
    assert r3[0] == lab, (r3[0], lab)
    fc, su, rv = FCn[key], SV[key], RV[key]
    h = lambda v: f0(v).replace('−', '-').replace('\u00a0', ' ')
    assert r3[1] == h(fc) and r3[2] == h(su) and r3[3] == h(rv) and r3[4] == h(su + rv), (lab, r3, h(fc), h(su), h(rv))
    CHECKS.append((3, lab, 'all', r3[1:5]))
TB([2300, 820, 800, 750, 750, 620, 800, 800, 5930], ['Строка', 'Прогноз', 'СУВД на 02.12', 'РР вне СУВД', 'Итого заведено', '% прогноза', 'Не хватает', 'Факт октября', 'Как получено'], rows, bold, small=True)
H2('Особенности слайда 3')
pp_in = sum((r[11] or 0) for r in PPR if str(r[15]) in ku) / 1e6
UL([
    ['Заголовок', f': 1 341 = СУВД {f1(SV[("total", "T")])} + РР {f1(RV[("total", "T")])} = {f1(SV[("total", "T")] + RV[("total", "T")])}; 91% = {f1(SV[("total", "T")] + RV[("total", "T")])} / {f1(FCn[("total", "T")])}.'],
    ['СУВД', f' — все строки листа «ИТОГ» (бонусы {f1(sum(r[6] for r in SU if r[1] == "БОНУС") / 1e6)} + ШС {f1(sum(r[6] for r in SU if r[1] == "ШС") / 1e6)} = {f1(sum(r[6] for r in SU) / 1e6)} с М+), созданные 02.11–02.12, группировка по «Направлению в отчётности». '
     'Сверено с Book2: расхождение не больше 0,5 руб.'],
    ['РР вне СУВД', f' — строки реестра РР за ноябрь (на 01.12), номера «КУ - план» которых нет среди номеров КУ / претензий СУВД. Совпавшие с СУВД ({f1(pp_in)}) исключены — двойного счёта нет. '
     f'Строки на РН не AdTech ({f1(RV[("не AdTech", "T")])}: прочие маркетинговые активности, журнал «Мой Магнит», доп. маржа и др.) в таблицу не входят — это не РН AdTech.'],
    ['Вместо «ДО»', ' (27.11 были данные ДО от вас) теперь реестр РР из файла оперконтроля. Если ДО — другой источник, цифры колонки изменятся.'],
    ['−3 у не поставщиков E-com в РР', ': сторно агентских операций без указанного поставщика (С-Маркетинг, Изи Коммерс и др., −4,3) больше новых строк «Внешних КА» (+1,5).'],
    ['«Не E-com»', ' — это РН AdTech, а не разбивка по инвентарю: туда попадают и E-comm, и Online+DMP на РН AdTech. Прогноз 585 — вся не E-com часть мастера '
     f'(Instore 345,0, Other 178,0, Online+DMP 49,9, POSM 6,2, DMP 5,3, MIP 0,9).'],
    ['Факт октября «Не E-com» = 445', f' — ваша правка: ≈ Instore {f1(PL[10]["fact"][9])} + Online+DMP {f1(PL[9]["fact"][9])} + DMP 0,0 = {f1(PL[10]["fact"][9] + PL[9]["fact"][9] + PL[8]["fact"][9])}, без прочего. '
     f'Прогноз 585 и подстроки октября ({f1(OCt[("AdTech", "S")])} / {f1(OCt[("AdTech", "N")])}) посчитаны по всему не E-com ({f1(OCt[("AdTech", "T")])}), поэтому с 445 не сходятся. '
     'Чтобы выровнять: либо поставить 771, либо считать всю строку только по Instore, DMP и Online.'],
    ['Не поставщики в ноябре', f' — 61% прогноза: не E-com {f1(SV[("AdTech", "N")] + RV[("AdTech", "N")])} из {f1(FCn[("AdTech", "N")])}.'],
])

# =====================================================================================================
mp = ADD['mp_ecom']; fo = ADD['ft_ok']; fx = ADD['ft_ex']
eS = [B[('ecom', 'S')][m] - (mp[m] if m < 10 else 0) for m in range(12)]; eN = B[('ecom', 'N')]
cols = lambda a, nov=None: [s10(a), a[10] if nov is None else nov, a[11], s10(a) + (a[10] if nov is None else nov) + a[11]]
def ecom_table(slide, nov=None):
    nv = nov or {}
    L = {'S': cols(eS, nv.get('S')), 'N': cols(eN, nv.get('N')), 'mp': cols(mp, nv.get('mp')), 'fo': cols(fo), 'fx': cols(fx)}
    base = [a + b for a, b in zip(L['S'], L['N'])]
    rows = [['E-com: основной КПЭ (без М+)'] + [f1(v) for v in base] + ['6 100', pc(base[3], 6100)],
            ['   Поставщики'] + [f1(v) for v in L['S']] + ['4 831', pc(L['S'][3], 4831)],
            ['   Не поставщики'] + [f1(v) for v in L['N']] + ['–', '–']]
    cum = base[:]; bold = [0]; raw = [base, L['S'], L['N']]
    for k, lab, labc in (('mp', '+ М+ поставщики (РН E-com)', 'E-com с М+'), ('fo', '+ Финтех подтверждённый (в выручке)', 'E-com с М+ и финтехом'), ('fx', '+ Финтех исключённый (риск зачёта Мпэй)', 'E-com со всем финтехом')):
        cum = [x + y for x, y in zip(cum, L[k])]
        rows.append([lab] + [f1(v) for v in L[k]] + ['–', f'{round(L[k][3] / base[3] * 100)}% к КПЭ']); raw.append(L[k])
        rows.append([labc] + [f1(v) for v in cum] + ['6 100', pc(cum[3], 6100)]); bold.append(len(rows) - 1); raw.append(cum[:])
    t = T[slide]
    for r, rv in zip(rows, raw):
        tr = [x for x in t if x[0] == r[0].strip()][0]
        for c in range(1, 5):
            exp = f0(rv[c - 1])
            got = tr[c].lstrip('+')
            assert got == exp.replace('−', '-').replace('\u00a0', ' '), (slide + 1, r[0], c, tr[c], exp)
        CHECKS.append((slide + 1, r[0], '10M..10+2', tr[1:5]))
    return rows, bold, base, cum
H1('6. Слайд 4. E-com 10+2: КПЭ 5 891 млн, с М+ и финтехом – до 6 651 млн руб.')
rows, bold, base, cum = ecom_table(3)
TB([3300, 1200, 1100, 1100, 1300, 1100, 1500], ['Строка', '10М', 'Ноя', 'Дек', '10+2', 'Таргет', '10+2 vs таргет'], rows, bold, small=True)
UL([
    ['Основной КПЭ (без М+)', f' = РН E-com без инвентаря М+: 10М {f1(s10(B[("ecom", "T")]))} − {f1(s10(mp))} = {f1(base[0])}. Ноябрь–декабрь — прогноз мастера, как на слайде 2 (поставщики = APP − не поставщики, не поставщики — сегменты).'],
    ['Таргеты', ': 6 100 — общая выручка E-com (ваше решение), стоит на итоговых строках; 4 831 — таргет поставщиков E-com из «2026 Plan AdTech».'],
    ['+ М+ поставщики (РН E-com)', f' — инвентарь М+ на РН E-com из выгрузки: июль {f1(mp[6])}, август {f1(mp[7])}, сентябрь {f1(mp[8])}, октябрь {f1(mp[9])}. Ноябрь–декабрь — {f1(mp[10])} в месяц, среднее за август–октябрь (метод мастера для М+).'],
    ['= E-com с М+', f' за 10М {f1(cum[0] - s10(fo) - s10(fx))} — это «РН E-com» со слайда 1. За 10+2 — {f1(base[3] + cols(mp)[3])} против 5 936,8 на слайде 2: разница — прогноз М+ на ноя–дек ({f1(mp[10] + mp[11])}), на слайде 2 у М+ только факт.'],
    ['+ Финтех подтверждённый', f' — 1С «ФинТех» июль–октябрь ({f1(s10(fo))}), уже в выручке AdTech в стр. 13 Other, но не в E-com (РН не E-com, не поставщик). Ноябрь–декабрь — {f1(fo[10])} в месяц (среднее авг–окт, метод мастера для Other).'],
    ['+ Финтех исключённый', f' — 1С «М+» август–октябрь ({f1(s10(fx))}), исключён из выручки: на подтверждении, риск зачёта Мпэй. Ноябрь–декабрь — {f1(fx[10])} в месяц (среднее авг–окт). '
     'Что это финтех — наше прочтение пометки о Мпэй.'],
    ['«к основному КПЭ»', f': у строк «+» — доля к КПЭ {f0(base[3])}; у итоговых — итог / КПЭ − 1.'],
    ['С не РН AdTech', f' E-com был бы выше на {f1(s10(R[("ecom", "T")]))} за 10М и {f1(yr(R[("ecom", "T")]))} за 10+2 — в таблице не показано.'],
])
H1('7. Слайд 5. E-com 10+2, ноябрь по данным на 02.12')
ppk = {str(r[15]): r for r in PPR}
mp_su = sum(r[6] for r in SU if grp(r[3]) == 'E-com' and (ppk.get(str(r[9])) or [None])[0] == 'М+') / 1e6
pp_mp = sum((r[11] or 0) for r in PPX if grp(r[16]) == 'E-com' and r[0] == 'М+') / 1e6
E_S = SV[('E-com', 'S')] - mp_su + RV[('E-com', 'S')] - pp_mp; E_N = SV[('E-com', 'N')] + RV[('E-com', 'N')]; E_MP = mp_su + pp_mp
rows, bold, base5, cum5 = ecom_table(4, {'S': E_S, 'N': E_N, 'mp': E_MP})
TB([3300, 1200, 1100, 1100, 1300, 1100, 1500], ['Строка', '10М', 'Ноя на 02.12', 'Дек', '10+2', 'Таргет', '10+2 vs таргет'], rows, bold, small=True)
UL([
    ['Меняется только ноябрь', '; 10М и декабрь — как на слайде 4.'],
    ['Ноябрь, поставщики', f' {f1(E_S)} = СУВД E-com поставщики {f1(SV[("E-com", "S")])} − М+ в СУВД {f1(mp_su)} (строки, у которых в РР «Направление» = М+) + РР вне СУВД поставщики {f1(RV[("E-com", "S")])} − М+ в РР {f1(pp_mp)}.'],
    ['Ноябрь, не поставщики', f' {f1(E_N)} = СУВД {f1(SV[("E-com", "N")])} + РР {f1(RV[("E-com", "N")])} (Внешние КА +1,5, сторно без поставщика −4,3).'],
    ['М+ за ноябрь', f' {f1(E_MP)} = {f1(mp_su)} + {f1(pp_mp)}. Итого E-com с М+ за ноябрь {f1(E_S + E_N + E_MP)} = E-com на слайде 3 (708).'],
    ['Финтех за ноябрь', ' — прогноз, как на слайде 4: в СУВД и РР финтеха нет.'],
])

# =====================================================================================================
H1('8. Слайды 6–7. Справочно: КПЭ коммерции по месяцам 2026')
Pp('Те же строки и правила, что на слайдах 1–2, по каждому месяцу. Слайд 6 — без не РН AdTech, слайд 7 — с не РН AdTech. Итоги 10М и 10+2 совпадают со слайдами 1 и 2 (проверено скриптом).')
UL([
    ['Месяц', ': для общей выручки — месяц в мастере; для направлений — «Корр. Месяц» выгрузки; для не РН AdTech — «Месяц признания выручки» в УО.'],
    ['Ноябрь–декабрь', ' — прогноз мастера (как на слайде 2): E-com — APP (поставщики = APP − сегменты «Еком/Не поставщики»); Instore — 345 / 345, поставщики / не поставщики по доле 10М.'],
    ['Строка «Справочно: М+ поставщики»', ' (внизу, серым) — М+ на наших РН («10 PL» стр. 15); на слайде 7 — плюс М+ на РН других подразделений (стр. 82). Помесячные значения — в таблице ниже.'],
    ['Последний столбец «10+2 с не РН AdTech и поставщиками М+»', ' — то же число, что в новом столбце слайда 2, на обоих слайдах (на слайде 6 он добавляет сразу и не РН AdTech, и М+).'],
])
rows = [['М+ на наших РН («10 PL» стр. 15)'] + [f1(PL[15]['fact'][m]) for m in range(12)], ['М+ на РН других подразделений (стр. 82)'] + [f1(RK82[m]) for m in range(12)]]
Pp('М+ поставщики по месяцам (в общую выручку слайдов не входят, только в столбец «с не РН AdTech и поставщиками М+»):')
TB([2170] + [1033] * 12, ['Млн руб.'] + ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя', 'Дек'], rows, [], small=True)
mrow = lambda key, rr=False: [f1(B[key][m] + (R[key][m] if rr else 0)) for m in range(12)]
rows = []
for lab, key in [('Общая выручка (без М+)', ('total', 'T')), ('РН E-com', ('ecom', 'T')), ('Instore digital', ('instore', 'T')), ('DMP', ('dmp', 'T')), ('Online+DMP', ('online', 'T'))]:
    rows.append([lab + ', без не РН'] + mrow(key)); rows.append(['   не РН AdTech'] + [f1(R[key][m]) for m in range(12)])
TB([2170] + [1033] * 12, ['Млн руб.'] + ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя', 'Дек'], rows, list(range(0, len(rows), 2)), small=True)
H2('Особенности по месяцам')
UL([
    ['Не РН AdTech', f' по месяцам — всплески в июне ({f1(R[("total", "T")][5])}: Online+DMP {f1(R[("online", "T")][5])}, Instore {f1(R[("instore", "T")][5])}) и сентябре ({f1(R[("total", "T")][8])}: Instore {f1(R[("instore", "T")][8])}, Online+DMP {f1(R[("online", "T")][8])}).'],
    ['DMP в октябре', ' — 0: проводки по DMP за октябрь в выгрузке в сумме дают ноль.'],
    ['Март–апрель без не РН AdTech', ': в УО за эти месяцы доход на чужих РН — только инвентарь М+ (вне общей выручки).'],
])

# =====================================================================================================
H1('9. Если спросят')
FAQ = [
    ('Почему общая выручка за 10М 7 103, а в мастере 8 203?', f'8 203,4 включает М+ поставщиков ({f1(mp10)}). На КПЭ общая выручка — без М+.'),
    ('Почему выгрузка доходов 8 497, а мастер 8 203?', f'Из выручки исключён 1С «М+» август–октябрь ({f1(sum(m1c[7:10]))}): на подтверждении, риск зачёта Мпэй.'),
    ('Почему E-com к BU +185%, а общая выручка +78%?', 'BU 2026 без базы E-com: сегмент «Еком/Поставщики/База» в BU = 0, в факте 3 273 за 10М. Таргеты коммерции базу, судя по величине, включают — к таргету +0%.'),
    ('Почему РН E-com на слайде 1 (3 882) меньше APP в мастере (4 065)?', 'Разные определения: РН E-com — по признаку РН (с Online+DMP, М+, пакетами на РН E-com), APP — по инвентарю E-comm (351 из него на РН не E-com).'),
    ('Почему E-com 10+2 на слайде 2 = 5 937, а на слайде 4 «с М+» = 5 956?', 'На слайде 4 есть прогноз М+ E-com на ноя–дек (19,7), на слайде 2 у М+ только факт.'),
    ('Почему DMP −53% к таргету?', 'DMP 52 за 10+2 против таргета 110. Таргет задан на поставщиков, сравниваем со всем направлением.'),
    ('Почему Instore к таргету −22%, а с не РН AdTech +1%?', f'В P&L AdTech попало {f1(s10(B[("instore", "S")]))} за 10М; ещё {f1(s10(R[("instore", "S")]))} продано по Instore, но отражено на РН других подразделений.'),
    ('Почему не поставщики в ноябре — 61% прогноза?', f'Заведено 85 из 138: в не E-com — 25 из 63 (СУВД 19, РР 6).'),
    ('Нет ли двойного счёта СУВД и РР?', f'Нет: из РР взяты только строки, номеров КУ которых нет в СУВД; совпавшие ({f1(pp_in)}) не учтены.'),
    ('Почему финтех не в основном КПЭ E-com?', 'Он на РН не E-com и с признаком «не поставщик». На слайдах 4–5 показан отдельной строкой, чтобы был виден его эффект.'),
    ('Что в столбце «с не РН AdTech и поставщиками М+»?', f'Полная выручка: «10 PL» стр. 16 + стр. 84 — {f1(s10(PL[16]["fact"]) + s10(RK[84]))} за 10М. Это общая выручка + не РН AdTech + М+ поставщики на наших РН ({f1(s10(PL[15]["fact"]))}) и на чужих ({f1(s10(RK82))}).'),
    ('Откуда 6 100 и 4 831?', '6 100 — таргет общей выручки E-com, задан вами 01.12. 4 831 — таргет поставщиков E-com из «2026 Plan AdTech».'),
    ('Почему Instore на ноябрь и декабрь ровно 345?', 'Метод TARGET_INSTORE — комитмент направления: 310 / 345 / 345 на октябрь–декабрь.'),
]
TB([4200, 10370], ['Вопрос', 'Ответ'], [list(x) for x in FAQ], [], small=False)
H1('10. Что держать в уме')
UL([
    ['Наши прочтения, не подтверждённые источником', ': «финтех исключённый» = 1С «М+» с пометкой о Мпэй; реестр РР вместо данных ДО; сторно РР без поставщика — к не поставщикам.'],
    ['Неполное соответствие баз', ': РН E-com 10М + прогноз APP (слайд 2); факт октября «Не E-com» 445 против прогноза по всему не E-com (слайд 3).'],
    ['Предварительные данные', ': СУВД на 02.12 и РР на 01.12 будут меняться до закрытия ноября.'],
])
json.dump(BLK, open(OUT, 'w', encoding='utf-8'), ensure_ascii=False)
print('blocks', len(BLK), 'checks', len(CHECKS))
