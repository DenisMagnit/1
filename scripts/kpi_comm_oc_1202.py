"""KPI_Comm 1202: operational control of November as of 02.12 (СУВД + РР) on slide 3, and an alternative E-com slide
with November filled by these preliminary data.

СУВД = sheet 'ИТОГ' of the operational control file (bonuses + ШС created 02.11-02.12, by 'Направление в отчетности');
РР = sheet 'PP' (register on 01.12, November): rows whose КУ / claim number is not in СУВД (no double count).
Usage: python3 -I kpi_comm_oc_1202.py SRC.pptx OUT.pptx oc.xlsx master.xlsx mon.pkl
"""
import sys, os, re, pickle, collections, copy, openpyxl
from lxml import etree
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import oct_data
from slide_dup import dup_slide, title_shape
from pptx import Presentation
from pptx.oxml.ns import qn

SRC, OUT, OC, MASTER, MON = sys.argv[1:6]
# ---------------- preliminary data 02.12
wb = openpyxl.load_workbook(OC, read_only=True, data_only=True)
SU = [r for r in wb['ИТОГ'].iter_rows(min_row=4, values_only=True) if r[1] in ('ШС', 'БОНУС') and isinstance(r[6], (int, float))]
PP = [r for r in wb['PP'].iter_rows(min_row=4, values_only=True) if (r[0] or r[1]) and r[9] == 11]
assert abs(sum(r[6] for r in SU) / 1e6 - 1403.45) < 0.01                    # = pivot 'ИТОГ' (общий итог)
su_ku = {str(r[5]) for r in SU}
PPX = [r for r in PP if str(r[15]) not in su_ku]                            # register rows not in СУВД
grp = lambda rn: ('E-com' if str(rn).startswith('E-Commerce_Adtech') else 'М+' if 'М-плюс' in str(rn)
                  else 'AdTech' if str(rn).startswith('AdTech_') else 'не AdTech')
# supplier flag: СУВД - column 'Направление' of the pivot; РР - external clients and storno without a supplier are non-suppliers
su_flag = lambda r: 'N' if r[7] == 'Не поставщик' else 'S'
pp_flag = lambda r: 'N' if r[0] == 'Внешние КА' or (r[0] == 'Сторно' and not r[4]) else 'S'
SUVD, RR = collections.Counter(), collections.Counter()
for r in SU: SUVD[grp(r[3])] += r[6] / 1e6; SUVD[(grp(r[3]), su_flag(r))] += r[6] / 1e6
for r in PPX: RR[grp(r[16])] += (r[11] or 0) / 1e6; RR[(grp(r[16]), pp_flag(r))] += (r[11] or 0) / 1e6
assert 'не AdTech' not in SUVD
# E-com November for the KPI: suppliers / non-suppliers without M+ (M+ = register direction 'М+')
ppk = {str(r[15]): r for r in PP}
mp_su = sum(r[6] for r in SU if grp(r[3]) == 'E-com' and (ppk.get(str(r[9])) or [None])[0] == 'М+') / 1e6
E_S = SUVD[('E-com', 'S')] - mp_su + sum((r[11] or 0) for r in PPX if grp(r[16]) == 'E-com' and pp_flag(r) == 'S' and r[0] != 'М+') / 1e6
E_N = SUVD[('E-com', 'N')] + RR[('E-com', 'N')]
E_MP = mp_su + sum((r[11] or 0) for r in PPX if grp(r[16]) == 'E-com' and r[0] == 'М+') / 1e6
assert abs(E_S + E_N + E_MP - SUVD['E-com'] - RR['E-com']) < 0.01
print('СУВД', {k: round(v, 2) for k, v in SUVD.items()}, '| РР вне СУВД', {k: round(v, 2) for k, v in RR.items()})
print(f'E-com Nov: S {E_S:.2f} N {E_N:.2f} M+ {E_MP:.2f} total {E_S + E_N + E_MP:.2f}')

num = lambda v: f'{round(v):,}'.replace(',', ' ') if round(v) else '0'
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
def put(cell, text, fill=None):
    runs = [r for pp in cell.text_frame.paragraphs for r in pp.runs]
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
    runs[0]._r.find(qn('a:rPr')).set('lang', lang(text))
    if fill:
        pr = cell._tc.find(qn('a:tcPr'))
        old = [e for e in pr if e.tag in (qn('a:noFill'), qn('a:solidFill'))][0]
        new = etree.Element(qn('a:solidFill')); etree.SubElement(new, qn('a:srgbClr')).set('val', fill)
        old.addprevious(new); pr.remove(old)
def set_title(s, text):
    pr = title_shape(s).text_frame.paragraphs[0]
    for r in pr.runs[1:]: r._r.getparent().remove(r._r)
    pr.runs[0].text = text; pr.runs[0]._r.find(qn('a:rPr')).set('lang', 'ru-RU')

p = Presentation(SRC)
# ================= slide 3: November in СУВД and РР on 02.12 vs forecast
S, PL = oct_data.load(MASTER)
FC = {'E-com': S[10]['fact'][10], 'М+': PL[15]['fact'][10]}
FC['total'] = PL[16]['fact'][10] - FC['М+']; FC['AdTech'] = FC['total'] - FC['E-com']
s3 = p.slides[2]
t = [sh for sh in s3.shapes if sh.has_table][0].table
assert [t.cell(0, c).text.strip() for c in range(4)] == ['Ноябрь 2026, млн руб.', 'Прогноз', 'СУВД', 'ДО'], [t.cell(0, c).text for c in range(4)]
put(t.cell(0, 2), 'СУВД на 02.12'); put(t.cell(0, 3), 'РР вне СУВД')
rows = {1: ('total', SUVD['E-com'] + SUVD['AdTech'], RR['E-com'] + RR['AdTech']), 2: ('E-com', SUVD['E-com'], RR['E-com']),
        3: ('AdTech', SUVD['AdTech'], RR['AdTech']), 4: ('М+', SUVD['М+'], RR['М+'])}
res = {}
num3 = lambda v: num(v).replace(' ', '\u00a0')                          # slide 3 uses NBSP as thousands separator
norm = lambda s: s.replace('\u00a0', ' ').strip()
for ri, (k, su, rr) in rows.items():
    fc = FC[k]; tot = su + rr
    assert norm(t.cell(ri, 1).text) == num(fc), (ri, t.cell(ri, 1).text, fc)
    old = [t.cell(ri, c).text for c in range(2, 7)]
    put(t.cell(ri, 2), num3(su)); put(t.cell(ri, 3), num3(rr)); put(t.cell(ri, 4), num3(tot))
    put(t.cell(ri, 5), f'{round(tot / fc * 100)}%')
    put(t.cell(ri, 6), ('-' + num3(fc - tot)) if fc > tot else ('+' + num3(tot - fc)))
    res[k] = (fc, su, rr, tot)
    print(t.cell(ri, 0).text, '|', old, '->', [t.cell(ri, c).text for c in range(2, 7)])
# supplier / non-supplier sub-rows under total, E-com and non-E-com
D = pickle.load(open(MON, 'rb'))
seg = lambda ks, m: sum(S[k]['fact'][m] for k in ks)
FCS = {('total', 'S'): D['B'][('total', 'S')][10], ('total', 'N'): D['B'][('total', 'N')][10],
       ('E-com', 'S'): seg((13, 14), 10), ('E-com', 'N'): seg((15, 16), 10)}
OCS = {('total', 'S'): D['B'][('total', 'S')][9], ('total', 'N'): D['B'][('total', 'N')][9],
       ('E-com', 'S'): seg((13, 14), 9), ('E-com', 'N'): seg((15, 16), 9)}
for X in (FCS, OCS):
    for g in 'SN': X[('AdTech', g)] = X[('total', g)] - X[('E-com', g)]
assert abs(FCS[('total', 'S')] + FCS[('total', 'N')] - FC['total']) < 0.05 and abs(FCS[('E-com', 'S')] + FCS[('E-com', 'N')] - FC['E-com']) < 0.05
for g in 'SN':
    SUVD[('total', g)] = SUVD[('E-com', g)] + SUVD[('AdTech', g)]; RR[('total', g)] = RR[('E-com', g)] + RR[('AdTech', g)]
for k in ('total', 'E-com', 'AdTech'):
    assert abs(SUVD[(k, 'S')] + SUVD[(k, 'N')] - res[k][1]) < 0.01 and abs(RR[(k, 'S')] + RR[(k, 'N')] - res[k][2]) < 0.01, k
trs = t._tbl.findall(qn('a:tr'))
assert norm(t.cell(1, 7).text) == num(OCS[('total', 'S')] + OCS[('total', 'N')]) and norm(t.cell(2, 7).text) == num(OCS[('E-com', 'S')] + OCS[('E-com', 'N')])
tmpl = trs[2]                                                              # E-com row as template, not bold
for main_tr, k in ((trs[3], 'AdTech'), (trs[2], 'E-com'), (trs[1], 'total')):
    for g, lab in (('N', 'Не поставщики'), ('S', 'Поставщики')):
        tr = copy.deepcopy(tmpl)
        main_tr.addnext(tr)
        for rp in tr.iter(qn('a:rPr')): rp.set('b', '0')
        tcs = tr.findall(qn('a:tc'))
        fc, su, rr, oc = FCS[(k, g)], SUVD[(k, g)], RR[(k, g)], OCS[(k, g)]
        tot = su + rr
        vals = ['\u00a0\u00a0\u00a0' + lab, num3(fc), num3(su), num3(rr), num3(tot), f'{round(tot / fc * 100)}%',
                ('-' + num3(fc - tot)) if fc > tot else ('+' + num3(tot - fc)), num3(oc)]
        for tc_, v in zip(tcs, vals):
            runs = list(tc_.iter(qn('a:r')))
            runs[0].find(qn('a:t')).text = v
            for r_ in runs[1:]: r_.getparent().remove(r_)
        print(f'{k:7} {g}: fc {fc:7.1f} СУВД {su:7.1f} РР {rr:6.1f} итого {tot:7.1f} {tot / fc:5.0%} окт {oc:7.1f}')
# borders of value cells: dashed line under the last row of each group (total, E-com, non-E-com, M+), none inside a group
trs = t._tbl.findall(qn('a:tr'))
labs = [''.join(x.text or '' for x in tr.findall(qn('a:tc'))[0].iter(qn('a:t'))) for tr in trs]
DASH = copy.deepcopy(trs[[i for i, l in enumerate(labs) if l.strip() == 'E-com'][0]].findall(qn('a:tc'))[1].find(qn('a:tcPr')).find(qn('a:lnB')))
assert DASH.find(qn('a:prstDash')) is not None and DASH.find(qn('a:prstDash')).get('val') == 'sysDash'
def set_ln(tc_, side, dashed):
    pr = tc_.find(qn('a:tcPr')); old = pr.find(qn(side))
    if dashed: new = copy.deepcopy(DASH); new.tag = qn(side)
    else: new = etree.fromstring(f'<a:{side[2:]} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="0" cap="flat" cmpd="sng" algn="ctr"><a:noFill/></a:{side[2:]}>')
    old.addprevious(new); pr.remove(old)
last = len(trs) - 1
for i in range(2, len(trs)):                                               # total row (1) keeps its own bottom line
    sub_i = labs[i].startswith('\u00a0')
    end = i == last or (sub_i and not labs[i + 1].startswith('\u00a0'))
    for tc_ in trs[i].findall(qn('a:tc'))[1:]:
        set_ln(tc_, 'a:lnB', end)
    if i < last:
        for tc_ in trs[i + 1].findall(qn('a:tc'))[1:]:
            set_ln(tc_, 'a:lnT', end)
for tc_ in trs[2].findall(qn('a:tc'))[1:]: set_ln(tc_, 'a:lnT', False)
# row heights: header 0.60", main rows 0.42", sub-rows 0.36"
gf3 = [sh for sh in s3.shapes if sh.has_table][0]
H = []
for i, tr in enumerate(t._tbl.findall(qn('a:tr'))):
    lab = ''.join(x.text or '' for x in tr.findall(qn('a:tc'))[0].iter(qn('a:t')))
    h = 548640 if i == 0 else (329184 if lab.startswith('\u00a0') else 384048)
    tr.set('h', str(h)); H.append(h)
gf3.height = sum(H)
TOT = res['total'][3]
set_title(s3, f'Прогноз по заведённым операциям ноябрь. В СУВД и РР на 02.12 = {num(TOT)} млн руб. = {round(TOT / FC["total"] * 100)}% прогноза'.replace(f'= {num(TOT)}', f'= {num3(TOT)}'))
sub = [sh for sh in s3.shapes if sh.has_text_frame and sh.text_frame.text.startswith('Операции в СУВД')]
if sub:
    pr = sub[0].text_frame.paragraphs[0]
    for r in pr.runs[1:]: r._r.getparent().remove(r._r)
    pr.runs[0].text = 'СУВД на 02.12 и реестр РР вне СУВД против прогноза'
    pr.runs[0]._r.find(qn('a:rPr')).set('lang', 'ru-RU')

# ================= alternative E-com slide: November = preliminary data on 02.12
B, ADD = D['B'], D['ADD']
mp = ADD['mp_ecom']
s4 = [x for x in p.slides if any(sh.name == 'E-com KPI and add-ons' for sh in x.shapes)][0]
i4 = list(p.slides).index(s4)
s5 = dup_slide(p, s4)
lst = p.slides._sldIdLst; me = [e for e in lst if p.part.related_part(e.get(qn('r:id'))) is s5.part][0]
lst.remove(me); lst.insert(i4 + 1, me)
gf = [sh for sh in s5.shapes if sh.name == 'E-com KPI and add-ons'][0]; gf.name = 'E-com KPI and add-ons 02.12'
t = gf.table
lab = [t.cell(r, 0).text.strip('  ') for r in range(len(t.rows))]
assert lab[2:] == ['E-com: основной КПЭ (без М+)', 'Поставщики', 'Не поставщики', '+ М+ поставщики (РН E-com)', 'E-com с М+',
                   '+ Финтех подтверждённый (в выручке)', 'E-com с М+ и финтехом', '+ Финтех исключённый (риск зачёта Мпэй)', 'E-com со всем финтехом'], lab
assert t.cell(1, 2).text == 'Ноя' and t.cell(0, 2).text == 'Прогноз' and t.cell(0, 6).text == 'Таргет'
put(t.cell(0, 2), 'Предв. / прогноз'); put(t.cell(1, 2), 'Ноя на 02.12')
eS = [B[('ecom', 'S')][m] - (mp[m] if m < 10 else 0) for m in range(12)]
eN = B[('ecom', 'N')]
nov = {'S': E_S, 'N': E_N, 'mp': E_MP, 'fo': ADD['ft_ok'][10], 'fx': ADD['ft_ex'][10]}   # fintech: no data in СУВД / РР -> forecast as on the main slide
line = lambda a10, nv, dec: [a10, nv, dec, a10 + nv + dec]
L = {'S': line(sum(eS[:10]), nov['S'], eS[11]), 'N': line(sum(eN[:10]), nov['N'], eN[11]),
     'mp': line(sum(mp[:10]), nov['mp'], mp[11]), 'fo': line(sum(ADD['ft_ok'][:10]), nov['fo'], ADD['ft_ok'][11]),
     'fx': line(sum(ADD['ft_ex'][:10]), nov['fx'], ADD['ft_ex'][11])}
base = [a + b for a, b in zip(L['S'], L['N'])]
TG_E, TG_S = float(t.cell(2, 6).text.replace(' ', '')), float(t.cell(3, 6).text.replace(' ', ''))
def pctf(a, b):
    n = round((a / b - 1) * 100)
    return ('0%' if n == 0 else f'{n:+d}%'), ('CCFFCC' if n > 5 else 'FFEB9C' if n >= -5 else 'FFC7CE')
signed = lambda v: '+' + num(v) if round(v) > 0 else num(v)
def fill_row(r, vals, add=False):
    old = [t.cell(r, c).text for c in (1, 2, 3, 4)]
    for c, v in zip((1, 2, 3, 4), vals): put(t.cell(r, c), signed(v) if add else num(v))
    assert t.cell(r, 1).text == old[0] and t.cell(r, 3).text == old[2], (r, old, [t.cell(r, c).text for c in (1, 2, 3, 4)])  # 10M and Dec unchanged
    return old
fill_row(2, base); fill_row(3, L['S']); fill_row(4, L['N'])
put(t.cell(2, 7), *pctf(base[3], TG_E)); put(t.cell(3, 7), *pctf(L['S'][3], TG_S))
cum = base[:]
for ra, rc, k in ((5, 6, 'mp'), (7, 8, 'fo'), (9, 10, 'fx')):
    cum = [x + y for x, y in zip(cum, L[k])]
    fill_row(ra, L[k], add=True); fill_row(rc, cum)
    n = round(L[k][3] / base[3] * 100); put(t.cell(ra, 8), '0%' if n == 0 else f'{n:+d}%')
    n = round((cum[3] / base[3] - 1) * 100); put(t.cell(rc, 8), '0%' if n == 0 else f'{n:+d}%')
    put(t.cell(rc, 7), *pctf(cum[3], TG_E))
nb = lambda v: num(v).replace(' ', ' ')
set_title(s5, f'E-com 10+2, ноябрь по данным на 02.12: КПЭ {nb(base[3])} млн, с М+ и финтехом – до {nb(cum[3])} млн руб.')
for r in range(len(t.rows)):
    print(' | '.join(t.cell(r, c).text for c in range(len(t.columns))))
for sl in (s3, s5):                                                         # proofing language per run on edited slides
    for r in sl._element.iter(qn('a:r')):
        tx = r.find(qn('a:t')).text or ''
        if tx.strip(): r.get_or_add_rPr().set('lang', lang(tx))
p.save(OUT)
print('saved', OUT, len(p.slides))
