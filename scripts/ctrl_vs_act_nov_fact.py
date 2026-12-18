"""Forecast accuracy file (CTRL vs ACT AdTech 2026): November ACT from Master_AT_Nov_v6, December prepared with the 11+1 forecast.

Same steps as the October update (October ACT, November prepared with 10+2):
- 'AdTech Ноябрь' column C (ACT) and 'CTRL Ноябрь' column B (ACT) = master '10 PL', November (ACT), рубли (2 decimals);
  comments in column I for the material deviations (by directions / articles of '10 PL': ACT v6 vs 10+2 of Master_AT_Oct_vF_upd).
- new sheets 'AdTech Декабрь' / 'CTRL Декабрь' (copies of the November templates): CTRL = master December (FC, 11+1), ACT empty.
- 'AdTech 2026': December block in AF:AK (as the November block, links to 'AdTech Декабрь'); 'С Июля' moved to AL:AQ and adds
  December when its ACT is filled (same rule as the other months).
Written in the sheet XML (conditional formatting, styles and the other sheets stay as they are); cached values computed here;
calcChain removed and full recalculation on open set, so Excel rebuilds both. Author names and the local path removed.
Usage: python3 -I ctrl_vs_act_nov_fact.py MASTER.xlsx CTRL_IN.xlsx CTRL_OUT.xlsx
"""
import sys, re, zipfile, uuid, openpyxl
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI

MASTER, IN, OUT = sys.argv[1:4]
NOV, DEC = 14, 15                                                       # '10 PL' columns (0-based) of Ноя / Дек
wm = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
pl = list(wm['10 PL'].iter_rows(min_row=1, max_row=90, max_col=17, values_only=True))
assert pl[2][NOV] == 'ACT' and pl[2][DEC] == 'FC' and pl[3][NOV] == 'Ноя' and pl[3][DEC] == 'Дек', (pl[2][NOV:DEC + 1], pl[3][NOV:DEC + 1])
ROW = {'Gross': 'Gross Revenue', 'DC': 'Direct cost', 'PEX': 'PEX (без индексации ФОТ)', 'OPEX_P': 'Other PEX', 'MKT': 'Marketing',
       'IT': 'IT', 'OOPEX': 'Other OPEX', 'OPEX': 'OPEX', 'EBITDA': 'EBITDA', 'Capex': 'Capex', 'FCF': 'FCF'}
def month(col):
    v = {}
    for k, lab in ROW.items():
        hit = [r for r in pl if r[1] == lab and r[2] is None]
        assert len(hit) == 1, (lab, len(hit)); v[k] = round(hit[0][col], 2)
    assert abs(v['OPEX'] - (v['PEX'] + v['OPEX_P'] + v['MKT'] + v['IT'] + v['OOPEX'])) < 0.05
    assert abs(v['EBITDA'] - (v['Gross'] + v['DC'] + v['OPEX'])) < 0.05 and abs(v['FCF'] - (v['EBITDA'] + v['Capex'])) < 0.05
    v['NR'] = round(v['Gross'] + v['DC'], 2); v['OPEX'] = round(v['PEX'] + v['OPEX_P'] + v['MKT'] + v['IT'] + v['OOPEX'], 2)
    v['EBITDA'] = round(v['NR'] + v['OPEX'], 2); v['FCF'] = round(v['EBITDA'] + v['Capex'], 2)
    return v
ACT, FC = month(NOV), month(DEC)
print('Nov ACT', {k: round(x / 1e6, 2) for k, x in ACT.items()}); print('Dec FC ', {k: round(x / 1e6, 2) for k, x in FC.items()})
COMMENTS = {5: ('1) E-com (APP) ниже прогноза почти на 190 млн руб.\n2) Other и Instore digital ниже прогноза на 130 млн руб.\n'
                '3) Выше прогноза DMP+Online, ММТ (1С), М+ и Cross-Format', 48),
            10: ('Закупка трафика ниже прогноза (DMP+Online, CM)', None),
            12: ('Рекламный сбор ниже прогноза', None)}
assert all(len(s) <= 57 for t, _ in COMMENTS.values() for s in t.split('\n'))

z = zipfile.ZipFile(IN)
F = {i.filename: z.read(i.filename) for i in z.infolist()}
INFO = {i.filename: i for i in z.infolist()}
wbx = F['xl/workbook.xml'].decode(); rels = F['xl/_rels/workbook.xml.rels'].decode()
rid = {re.search(r'Id="([^"]+)"', t).group(1): re.search(r'Target="([^"]+)"', t).group(1) for t in re.findall(r'<Relationship [^>]*>', rels)}
SH = {n: 'xl/' + rid[r] for n, r in re.findall(r'<sheet name="([^"]+)" sheetId="\d+" r:id="([^"]+)"/>', wbx)}
assert 'AdTech Декабрь' not in SH and set(SH) >= {'AdTech 2026', 'AdTech Ноябрь', 'AdTech Октябрь', 'CTRL Ноябрь'}
num = lambda v: repr(float(v))
esc = lambda s: s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
def inline(ref, style, text):
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{esc(text)}</t></is></c>'
def get_cell(x, ref):
    m = re.search(r'<c r="%s"(?: [^>]*?)?(?:/>|>.*?</c>)' % ref, x, re.S); assert m, ref; return m.group(0)
def style(cell): return re.search(r' s="(\d+)"', cell).group(1)
def set_cell(x, ref, new): return x.replace(get_cell(x, ref), new, 1)
def set_val(x, ref, v):
    return set_cell(x, ref, f'<c r="{ref}" s="{style(get_cell(x, ref))}"><v>{num(v)}</v></c>')
def set_formula(x, ref, f, v):                                         # explicit formula; v None -> "" result
    s = style(get_cell(x, ref))
    return set_cell(x, ref, f'<c r="{ref}" s="{s}" t="str"><f>{esc(f)}</f><v></v></c>' if v is None else
                    f'<c r="{ref}" s="{s}"><f>{esc(f)}</f><v>{num(v)}</v></c>')
def set_cache(x, ref, v):                                               # keep formula (incl. shared), new cache
    c = get_cell(x, ref); fm = re.search(r'<f[^>]*/>|<f[^>]*>.*?</f>', c).group(0)
    return set_cell(x, ref, f'<c r="{ref}" s="{style(c)}">{fm}<v>{num(v)}</v></c>')
nz = lambda v: 0 if v in ('', None) else v

# ---------- month sheet 'AdTech <month>': rows 5..14 = Gross, DC, NR, PEX, Other PEX, Marketing, IT, Other OPEX, OPEX, EBITDA
KEYS = ['Gross', 'DC', 'NR', 'PEX', 'OPEX_P', 'MKT', 'IT', 'OOPEX', 'OPEX', 'EBITDA']
def month_sheet(x, act, ctrl, title=None, comments=None):
    """act/ctrl: dict or None. Writes values to C / E, formulas C7/C13/C14, E7/E13/E14, caches D..H."""
    for col, v in (('C', act), ('E', ctrl)):
        if v is None: continue
        for i, k in enumerate(KEYS):
            r = 5 + i; ref = f'{col}{r}'
            if k == 'NR': x = set_formula(x, ref, f'SUM({col}5:{col}6)', v[k])
            elif k == 'OPEX': x = set_formula(x, ref, f'SUM({col}8:{col}12)', v[k])
            elif k == 'EBITDA': x = set_formula(x, ref, f'{col}7+{col}13', v[k])
            else: x = set_val(x, ref, v[k])
    for i, k in enumerate(KEYS):
        r = 5 + i
        d = act[k] / act['Gross'] if act else None; f_ = ctrl[k] / ctrl['Gross'] if ctrl else None
        for ref, val in ((f'D{r}', d), (f'F{r}', f_), (f'G{r}', act[k] - ctrl[k] if act and ctrl else None),
                         (f'H{r}', d - f_ if act and ctrl else None)):
            c = get_cell(x, ref); fm = re.search(r'<f[^>]*/>|<f[^>]*>.*?</f>', c).group(0)
            x = set_cell(x, ref, f'<c r="{ref}" s="{style(c)}" t="str">{fm}<v></v></c>' if val is None else
                         f'<c r="{ref}" s="{style(c)}">{fm}<v>{num(val)}</v></c>')
    if title: x = set_cell(x, 'C2', inline('C2', style(get_cell(x, 'C2')), title))
    for r, (txt, ht) in (comments or {}).items():
        x = set_cell(x, f'I{r}', inline(f'I{r}', style(get_cell(x, f'I{r}')), txt))
        if ht:
            row = re.search(r'<row r="%d" [^>]*>' % r, x).group(0)
            x = x.replace(row, re.sub(r' ht="[^"]*"| customHeight="1"', '', row).replace(f'<row r="{r}" ', f'<row r="{r}" ht="{ht}" customHeight="1" '), 1)
    return x

# ---------- CTRL sheet: rows 3..16 = Gross, DC, GM, GM%, PEX, Other PEX, Marketing, IT, Other OPEX, Total OPEX, EBITDA, EBITDA%, Capex, FCF
CK = ['Gross', 'DC', 'NR', 'GM%', 'PEX', 'OPEX_P', 'MKT', 'IT', 'OOPEX', 'OPEX', 'EBITDA', 'EB%', 'Capex', 'FCF']
def ctrl_sheet(x, col, v, other=None, head=None, date=None):
    for i, k in enumerate(CK):
        r = 3 + i; ref = f'{col}{r}'
        if k == 'GM%': x = set_formula(x, ref, f'IF({col}3="","",{col}5/{col}3)', v['NR'] / v['Gross'])
        elif k == 'EB%': x = set_formula(x, ref, f'IF({col}3="","",{col}13/{col}3)', v['EBITDA'] / v['Gross'])
        else: x = set_val(x, ref, v[k])
    if other is not None:                                               # E = B - C
        for i, k in enumerate(CK):
            r = 3 + i
            a = v['NR'] / v['Gross'] if k == 'GM%' else v['EBITDA'] / v['Gross'] if k == 'EB%' else v[k]
            b = other['NR'] / other['Gross'] if k == 'GM%' else other['EBITDA'] / other['Gross'] if k == 'EB%' else other[k]
            x = set_cache(x, f'E{r}', a - b)
    if head:
        for ref, t in head.items(): x = set_cell(x, ref, inline(ref, style(get_cell(x, ref)), t))
    if date:
        for ref in ('B2', 'C2', 'E2'): x = set_val(x, ref, date)
    return x

nov_tpl, ctrl_tpl = F[SH['AdTech Ноябрь']].decode(), F[SH['CTRL Ноябрь']].decode()
# November CTRL (10+2) values as they are in the file
NOV_CTRL = {k: float(re.search(r'<c r="E%d"[^>]*>(?:<f>[^<]*</f>)?<v>([^<]+)</v>' % (5 + i), nov_tpl).group(1)) for i, k in enumerate(KEYS)}
cn = {k: float(re.search(r'<c r="C%d"[^>]*>(?:<f>[^<]*</f>)?<v>([^<]+)</v>' % (3 + i), ctrl_tpl).group(1)) for i, k in enumerate(CK)}
assert all(abs(cn[k] - NOV_CTRL[k]) < 0.02 for k in KEYS if k in cn), 'CTRL Ноябрь and AdTech Ноябрь differ'
NOV_CTRL['Capex'], NOV_CTRL['FCF'] = cn['Capex'], cn['FCF']
assert '<c r="C5" s="57"/>' in nov_tpl and '<c r="B3" s="48"/>' in ctrl_tpl, 'November ACT already filled'
new = {}
new[SH['AdTech Ноябрь']] = month_sheet(nov_tpl, ACT, NOV_CTRL, comments=COMMENTS)
new[SH['CTRL Ноябрь']] = ctrl_sheet(ctrl_tpl, 'B', ACT, other=NOV_CTRL)
guid = lambda: '{%s}' % str(uuid.uuid4()).upper()
dec_ad = re.sub(r'xr:uid="\{[^}]+\}"', f'xr:uid="{guid()}"', month_sheet(nov_tpl, None, FC, title='Декабрь'), count=1)
dec_ct = re.sub(r'xr:uid="\{[^}]+\}"', f'xr:uid="{guid()}"',
                ctrl_sheet(ctrl_tpl, 'C', FC, head={'C1': '11+1', 'E1': 'ACT VS 11+1'}, date=46357), count=1)   # 46357 = 01.12.2026
assert 'tabSelected' not in dec_ad and 'tabSelected' not in dec_ct

# ---------- 'AdTech 2026'
x = F[SH['AdTech 2026']].decode()
mon = {}                                                                # month -> (ACT list rows 5..14 or None, CTRL list)
for nm in ('Июль', 'Август', 'Сентябрь', 'Октябрь'):
    t = F[SH[f'AdTech {nm}']].decode()
    g = lambda col, r: float(re.search(r'<c r="%s%d"[^>]*>(?:<f[^>]*>[^<]*</f>|<f[^>]*/>)?<v>([^<]+)</v>' % (col, r), t).group(1))
    mon[nm] = ([g('C', r) for r in range(5, 15)], [g('E', r) for r in range(5, 15)])
mon['Ноябрь'] = ([ACT[k] for k in KEYS], [NOV_CTRL[k] for k in KEYS]); mon['Декабрь'] = (None, [FC[k] for k in KEYS])
rows = {int(n): m.group(0) for m in re.finditer(r'<row r="(\d+)"[^>]*>.*?</row>', x, re.S) for n in [m.group(1)]}
def cells(row): return {re.match(r'<c r="([A-Z]+)', c).group(1): c for c in re.findall(r'<c r="[A-Z]+\d+"(?: [^>]*?)?(?:/>|>.*?</c>)', row, re.S)}
def shift(c, col):                                                      # copy a cell to another column (no formula)
    return re.sub(r'<c r="[A-Z]+(\d+)"', lambda m: f'<c r="{col}{m.group(1)}"', c, count=1)
OLD = {r: cells(rows[r]) for r in range(1, 14)}
for r in range(1, 14):
    c = dict(OLD[r])
    for k in range(6):
        nov, dec, tot = L(CI('Z') + k), L(CI('AF') + k), L(CI('AL') + k)
        c[dec] = shift(OLD[r][nov], dec)                                 # header / style template of the November block
        c[tot] = shift(OLD[r][L(CI('AF') + k)], tot)                     # 'С Июля' moved
    if r == 1:
        c['AF'] = inline('AF1', style(OLD[1]['Z']), 'Декабрь')
    if r >= 4:
        m = r + 1; act, ctl = mon['Ноябрь'][0][r - 4], mon['Ноябрь'][1][r - 4]
        g4a, g4c = mon['Ноябрь'][0][0], mon['Ноябрь'][1][0]
        def fcell(col, f, v, src):
            s = style(src); return (f'<c r="{col}{r}" s="{s}" t="str"><f>{esc(f)}</f><v></v></c>' if v is None
                                    else f'<c r="{col}{r}" s="{s}"><f>{esc(f)}</f><v>{num(v)}</v></c>')
        for (c0, sh, data) in (('Z', 'AdTech Ноябрь', mon['Ноябрь']), ('AF', 'AdTech Декабрь', mon['Декабрь'])):
            a = data[0][r - 4] if data[0] else None; e = data[1][r - 4]
            a4 = data[0][0] if data[0] else None; e4 = data[1][0]
            cc = [L(CI(c0) + k) for k in range(6)]
            src = [OLD[r][L(CI('Z') + k)] for k in range(6)]
            pa = a / a4 if a is not None else None; pe = e / e4
            c[cc[0]] = fcell(cc[0], f"IF('{sh}'!C{m}=\"\",\"\",'{sh}'!C{m})", a, src[0])
            c[cc[1]] = fcell(cc[1], f'IF({cc[0]}{r}="","",{cc[0]}{r}/{cc[0]}$4)', pa, src[1])
            c[cc[2]] = fcell(cc[2], f"'{sh}'!E{m}", e, src[2])
            c[cc[3]] = fcell(cc[3], f'{cc[2]}{r}/{cc[2]}$4', pe, src[3])
            c[cc[4]] = fcell(cc[4], f'IF({cc[0]}{r}="","",{cc[0]}{r}-{cc[2]}{r})', None if a is None else a - e, src[4])
            c[cc[5]] = fcell(cc[5], f'IF({cc[0]}{r}="","",{cc[1]}{r}-{cc[3]}{r})', None if a is None else pa - pe, src[5])
        # 'С Июля' (AL:AQ): ACT = all months, CTRL = months with ACT
        order = [('B', 'D', 'Июль'), ('H', 'J', 'Август'), ('N', 'P', 'Сентябрь'), ('T', 'V', 'Октябрь'), ('Z', 'AB', 'Ноябрь'), ('AF', 'AH', 'Декабрь')]
        def tot(i):
            sa = sum(nz(mon[n][0][i] if mon[n][0] else None) for _, _, n in order)
            sc = sum(mon[n][1][i] for _, _, n in order if mon[n][0] is not None and mon[n][0][i] not in ('', None))
            return sa, sc
        sa, sc = tot(r - 4); sa4, sc4 = tot(0)
        f_act = 'B{r}+H{r}+N(N{r})+N(T{r})+N(Z{r})+N(AF{r})'.format(r=r)
        f_ctl = 'D{r}+J{r}+P{r}+IF(T{r}="",0,V{r})+IF(Z{r}="",0,AB{r})+IF(AF{r}="",0,AH{r})'.format(r=r)
        old_f = lambda col: re.search(r'<f[^>]*>', OLD[r][col]) is not None or '<f t="shared" si=' in OLD[r][col]
        assert old_f('AF') and old_f('AH') and old_f('AJ')
        c['AL'] = fcell('AL', f_act, sa, OLD[r]['AF']); c['AN'] = fcell('AN', f_ctl, sc, OLD[r]['AH'])
        c['AP'] = fcell('AP', f'IF(AL{r}="","",AL{r}-AN{r})', sa - sc, OLD[r]['AJ'])
        if old_f('AG'): c['AM'] = fcell('AM', f'IF(AL{r}="","",AL{r}/AL$4)', sa / sa4, OLD[r]['AG'])
        if old_f('AI'): c['AO'] = fcell('AO', f'AN{r}/AN$4', sc / sc4, OLD[r]['AI'])
        if old_f('AK'): c['AQ'] = fcell('AQ', f'IF(AL{r}="","",AM{r}-AO{r})', sa / sa4 - sc / sc4, OLD[r]['AK'])
    body = ''.join(c[k] for k in sorted(c, key=CI))
    head = re.match(r'<row [^>]*>', rows[r]).group(0)
    x = x.replace(rows[r], head + body + '</row>', 1)
sd = re.search(r'<sheetData>.*</sheetData>', x, re.S).group(0)                # shared formulas of Z:AK (si 8-15, 17-19) gone
assert not re.search(r'si="(8|9|1[0-57-9])"', sd) and sd.count('si="16"') == 9, 'orphan shared formulas'
# merges, conditional formatting of 'С Июля' moved, column widths: AL:AQ as the other blocks
x = x.replace('<mergeCells count="24">', '<mergeCells count="28"><mergeCell ref="AL1:AQ1"/><mergeCell ref="AL2:AM2"/>'
              '<mergeCell ref="AN2:AO2"/><mergeCell ref="AP2:AQ2"/>', 1)
for a, b in (('sqref="AJ4:AJ13"', 'sqref="AP4:AP13"'), ('sqref="AJ8:AJ10"', 'sqref="AP8:AP10"')):
    assert x.count(a) == 1; x = x.replace(a, b)
bar = lambda sq, p: (f'<conditionalFormatting sqref="{sq}"><cfRule type="dataBar" priority="{p}"><dataBar><cfvo type="min"/>'
                     f'<cfvo type="max"/><color rgb="FF63C384"/></dataBar></cfRule></conditionalFormatting>')
assert 'priority="38"' not in x and x.count('<pageMargins') == 1                # data bars of the November / December blocks
x = x.replace('<pageMargins', bar('AD4:AD13', 38) + bar('AD8:AD10', 39) + bar('AJ4:AJ13', 40) + bar('AJ8:AJ10', 41) + '<pageMargins')
cols_old = '<col min="2" max="37" width="7.6640625" customWidth="1"/><col min="38" max="55" width="9.1640625" customWidth="1"/>'
assert cols_old in x
x = x.replace(cols_old, '<col min="2" max="43" width="7.6640625" customWidth="1"/><col min="44" max="55" width="9.1640625" customWidth="1"/>')
new[SH['AdTech 2026']] = x

# ---------- package: two new sheets, no calcChain, full calc on load, no names / local path
new['xl/worksheets/sheet12.xml'] = dec_ad; new['xl/worksheets/sheet13.xml'] = dec_ct
assert 'xl/worksheets/sheet12.xml' not in F and 'rId16' not in rels and 'sheetId="16"' not in wbx
wbx = wbx.replace('<sheet name="AdTech Ноябрь"', '<sheet name="AdTech Декабрь" sheetId="16" r:id="rId16"/><sheet name="AdTech Ноябрь"', 1)
wbx = wbx.replace('<sheet name="CTRL Ноябрь"', '<sheet name="CTRL Декабрь" sheetId="17" r:id="rId17"/><sheet name="CTRL Ноябрь"', 1)
wbx = re.sub(r'<mc:AlternateContent[^>]*><mc:Choice Requires="x15"><x15ac:absPath [^>]*/></mc:Choice></mc:AlternateContent>', '', wbx)
wbx = re.sub(r'<calcPr ([^/]*)/>', lambda m: '<calcPr %s fullCalcOnLoad="1"/>' % m.group(1).strip(), wbx, count=1)
new['xl/workbook.xml'] = wbx
WS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'
rels = re.sub(r'<Relationship Id="[^"]+" Type="[^"]+/calcChain" Target="calcChain.xml"/>', '', rels)
rels = rels.replace('</Relationships>', f'<Relationship Id="rId16" Type="{WS}" Target="worksheets/sheet12.xml"/>'
                    f'<Relationship Id="rId17" Type="{WS}" Target="worksheets/sheet13.xml"/></Relationships>')
new['xl/_rels/workbook.xml.rels'] = rels
ct = F['[Content_Types].xml'].decode()
ct = ct.replace('<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>', '')
WCT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
ct = ct.replace('</Types>', f'<Override PartName="/xl/worksheets/sheet12.xml" ContentType="{WCT}"/>'
                f'<Override PartName="/xl/worksheets/sheet13.xml" ContentType="{WCT}"/></Types>')
new['[Content_Types].xml'] = ct
app = F['docProps/app.xml'].decode()
app = app.replace('<vt:i4>11</vt:i4>', '<vt:i4>13</vt:i4>').replace('<vt:vector size="11" baseType="lpstr">', '<vt:vector size="13" baseType="lpstr">')
app = app.replace('<vt:lpstr>AdTech Ноябрь</vt:lpstr>', '<vt:lpstr>AdTech Декабрь</vt:lpstr><vt:lpstr>AdTech Ноябрь</vt:lpstr>')
app = app.replace('<vt:lpstr>CTRL Ноябрь</vt:lpstr>', '<vt:lpstr>CTRL Декабрь</vt:lpstr><vt:lpstr>CTRL Ноябрь</vt:lpstr>')
new['docProps/app.xml'] = app
core = F['docProps/core.xml'].decode()
core = re.sub(r'<dc:creator>[^<]*</dc:creator>', '<dc:creator></dc:creator>', core)
core = re.sub(r'<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy></cp:lastModifiedBy>', core)
new['docProps/core.xml'] = core
order = [n for n in F if n != 'xl/calcChain.xml']
idx = order.index(SH['CTRL Июль']) + 1
order[idx:idx] = ['xl/worksheets/sheet12.xml', 'xl/worksheets/sheet13.xml']
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as zo:
    for n in order:
        d = new.get(n, F.get(n)); d = d.encode('utf-8') if isinstance(d, str) else d
        if n in INFO: zo.writestr(INFO[n], d)
        else: zo.writestr(zipfile.ZipInfo(n, date_time=INFO[SH['AdTech Ноябрь']].date_time), d, zipfile.ZIP_DEFLATED)
print('saved', OUT)
