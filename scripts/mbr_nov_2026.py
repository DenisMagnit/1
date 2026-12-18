"""MBR AdTech: October deck (user's AdTech_MBR_Oct_2026_1) -> November 2026 (user, 18.12).

User: «похожие слайды бери из моей версии бизнес-ревью, остальное обнови по мастеру»; slide 7 (revenue by directions) stays
in the MBR format (user, 18.12: «Слайд 7 MBR давай всё-таки версию из старого MBR сделаем») and is updated from the master.
Slides of the result:
 1 title            - MBR slide 1: 'MBR Ноябрь 2026', date 'Декабрь 2026'
 2 KPI              - review slide 1 (as is)
 3 non-RN process   - MBR slide 3: non-RN AdTech for 11М from the master (November preliminary)
 4 EBITDA cards     - MBR slide 4: Ноябрь / 11М / 11+1 from Master_AT_Nov_v6 ('13 Для слайда' EBITDA, '12 Сегменты' 60-67 non-RN)
 5-6 PL month / YTD - review slides 2, 3 (as is)
 7 directions       - MBR slide 7: Окт / Ноя / 11М / доля 11М - revenue in PL AdTech, non-RN AdTech, total income ('10 PL' projects
                      with their 'на РН ...' rows, risk rows by direction); chart Jan-Nov; comment Nov vs Oct; non-RN note
 8 revenue dynamics - review slide 10 (as is; replaces 'Обзор основных метрик')
 9 super-commission - MBR slide 9 (as is: not in the master, November fact and December forecast already there)
Review slides are copied with their charts, embedded workbooks, think-cell tags and OLE parts; the layout is mapped by name.
Every text run gets the proofing language by its content (CLAUDE.md); author names removed from the properties.
Usage: python3 -I mbr_nov_2026.py MBR_OCT.pptx REVIEW_NOV.pptx MASTER_v6.xlsx OUT.pptx
"""
import sys, re, os, io, copy, uuid, shutil, hashlib, tempfile, zipfile, subprocess, openpyxl
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

MBR, BR, MASTER, OUT = sys.argv[1:5]
SKILL = '/root/.claude/skills/synced/21dbc0c7-04e3-4e9b-9e7c-4a0943b4fd50_c35833a0-4a74-42e7-b608-a92271cb7453/pptx/scripts'
NOV = 10
# ======================= master
wb = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
assert wb['01 Config']['B6'].value == 11 and wb['13 Для слайда']['B4'].value == 11
EB = None
for r in wb['13 Для слайда'].iter_rows(min_row=8, max_row=32, max_col=31, values_only=True):
    if str(r[0]).strip() == 'EBITDA': EB = {'mBU': r[1], 'mACT': r[2], 'yBU': r[5], 'yACT': r[6], 'BU': r[13], 'FY': r[14], 'mon': r[19:31]}
assert abs(sum(EB['mon'][:11]) - EB['yACT']) < 1e-6 and abs(sum(EB['mon']) - EB['FY']) < 1e-6
SG = [r for r in wb['12 Сегменты'].iter_rows(min_row=60, max_row=67, max_col=14, values_only=True)]
assert all('/' in str(r[1]) for r in SG)
RT = [sum(r[2 + m] or 0 for r in SG) for m in range(12)]                    # non-RN AdTech (outside revenue / EBITDA)
num = lambda v: f'{int(abs(v) + 0.5):,}'.replace(',', ' ') if v >= 0 else '-' + f'{int(abs(v) + 0.5):,}'.replace(',', ' ')
def sgn(v):
    n = int(abs(v) + 0.5); t = f'{n:,}'.replace(',', ' ')
    return ('+' if v > 0 and n else '-' if v < 0 and n else '') + t
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
# directions: '10 PL' projects + their 'на РН ...' rows; non-RN AdTech = risk rows by direction
PL, RISK = {}, {}
for r in wb['10 PL'].iter_rows(min_row=4, max_row=95, max_col=16, values_only=True):
    mv = [(x or 0) / 1e6 if isinstance(x, (int, float)) else 0.0 for x in r[4:16]]
    if r[0] == 'Revenue' and r[1] == 'Выручка': PL[r[3]] = mv
    elif r[1] == 'Gross Revenue': PL['Gross'] = mv
    elif r[0] == 'Риск' and r[1] == 'Выручка': RISK[r[3]] = mv
DIR = {'APP': ['APP', 'APP на РН AdTech'], 'MIP': ['MIP'], 'Magnit Market': ['Magnit Market'], 'DMP+Analytics': ['DMP+ Analitycs'],
       'DMP+Online': ['DMP+Online', 'DMP+Online на РН Еком'], 'Instore digital': ['Instore digital', 'Instore digital на РН Еком'],
       'POSM': ['POSM', 'POSM на РН Еком'], 'Other': ['Other', 'Other на РН Еком'],
       'Кроссформатные пакеты': ['Кроссформатные пакеты', 'Кроссформатные пакеты на РН Еком'], 'М+ поставщики': ['М+ поставщики', 'М+ поставщики на РН Еком']}
RDIR = {'APP': 'APP', 'MIP': 'MIP', 'Magnit Market': 'Magnit Market', 'DMP+Analytics': 'DMP+ Analitycs', 'DMP+Online': 'DMP+Online',
        'Instore digital': 'Instore digital', 'POSM': 'POSM', 'Other': 'Other', 'Кроссформатные пакеты': 'Кроссформатные пакеты', 'М+ поставщики': 'М+'}
assert set(sum(DIR.values(), [])) == set(k for k in PL if k != 'Gross'), set(PL) ^ set(sum(DIR.values(), []))
assert abs(sum(RISK['Сверка со сплитом'])) < 1e-9 and set(RDIR.values()) | {'Сверка со сплитом'} == set(RISK), set(RISK)
D = {k: [sum(PL[p][m] for p in v) for m in range(12)] for k, v in DIR.items()}
DR = {k: RISK[v] for k, v in RDIR.items()}
assert all(abs(sum(D[k][m] for k in D) - PL['Gross'][m]) < 1e-6 and abs(sum(DR[k][m] for k in DR) - RT[m]) < 1e-6 for m in range(12))
GROUPS = {'MIP и Magnit Market': ['MIP', 'Magnit Market'], 'М+': ['М+ поставщики'], 'DMP': ['DMP+Online', 'DMP+Analytics']}
def dval(k, m, kind):                                                       # kind: 'pl' revenue in PL AdTech, 'nr' non-RN, 'tot' both
    if k in ('Gross Revenue', 'Итого не РН AdTech', 'Общий доход'):
        return {'pl': PL['Gross'][m], 'nr': RT[m], 'tot': PL['Gross'][m] + RT[m]}[kind]
    ks = GROUPS.get(k, [k])
    return sum((D[x][m] if kind != 'nr' else 0) + (DR[x][m] if kind != 'pl' else 0) for x in ks)

# ======================= package work: import review slides into the MBR package
W = tempfile.mkdtemp(); DM, DB = os.path.join(W, 'm'), os.path.join(W, 'b')
zipfile.ZipFile(MBR).extractall(DM); zipfile.ZipFile(BR).extractall(DB)
rd = lambda *p: open(os.path.join(*p), encoding='utf-8').read()
def wr(path, text):
    with open(path, 'w', encoding='utf-8') as f: f.write(text)
def rels(path):
    return [dict(re.findall(r'(\w+)="([^"]*)"', t)) for t in re.findall(r'<Relationship [^>]*/>', rd(path))]
def order(d):                                                               # slide files in presentation order
    pr = {x['Id']: x['Target'] for x in rels(os.path.join(d, 'ppt/_rels/presentation.xml.rels'))}
    return [pr[i] for i in re.findall(r'<p:sldId id="\d+" r:id="([^"]+)"/>', rd(d, 'ppt/presentation.xml'))]
MO, BO = order(DM), order(DB)
assert len(MO) == 9 and len(BO) == 12, (len(MO), len(BO))
lay_name = lambda d, f: re.search(r'<p:cSld name="([^"]*)"', rd(d, 'ppt/slideLayouts', f)).group(1)
LAY = {lay_name(DM, f): f for f in os.listdir(os.path.join(DM, 'ppt/slideLayouts')) if f.endswith('.xml')}
ct = rd(DM, '[Content_Types].xml')
md5 = lambda p: hashlib.md5(open(p, 'rb').read()).hexdigest()
def free(folder, stem, ext):
    i = 1
    while os.path.exists(os.path.join(DM, 'ppt', folder, f'{stem}{i}.{ext}')): i += 1
    return f'{stem}{i}.{ext}'
def reuse_or_copy(src, folder, stem):
    ext = src.rsplit('.', 1)[1]; h = md5(src)
    for f in sorted(os.listdir(os.path.join(DM, 'ppt', folder))):
        p = os.path.join(DM, 'ppt', folder, f)
        if os.path.isfile(p) and f.endswith('.' + ext) and md5(p) == h: return f
    n = free(folder, stem, ext); shutil.copy(src, os.path.join(DM, 'ppt', folder, n)); return n
def override(part, ctype):
    global ct
    assert f'PartName="{part}"' not in ct
    ct = ct.replace('</Types>', f'<Override PartName="{part}" ContentType="{ctype}"/></Types>')
CT = {'slide': 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
      'tags': 'application/vnd.openxmlformats-officedocument.presentationml.tags+xml',
      'chart': 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
      'chartStyle': 'application/vnd.ms-office.chartstyle+xml', 'chartColorStyle': 'application/vnd.ms-office.chartcolorstyle+xml'}
REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
def write_rels(path, items):
    wr(path, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' f'<Relationships xmlns="{REL}">' +
       ''.join(f'<Relationship Id="{x["Id"]}" Type="{x["Type"]}" Target="{x["Target"]}"' + (f' TargetMode="{x["TargetMode"]}"' if 'TargetMode' in x else '') + '/>'
               for x in items) + '</Relationships>')
def import_chart(src_name):
    n = free('charts', 'chart', 'xml'); shutil.copy(os.path.join(DB, 'ppt/charts', src_name), os.path.join(DM, 'ppt/charts', n)); override(f'/ppt/charts/{n}', CT['chart'])
    os.makedirs(os.path.join(DM, 'ppt/charts/_rels'), exist_ok=True)
    out = []
    for x in rels(os.path.join(DB, 'ppt/charts/_rels', src_name + '.rels')):
        t = x['Type'].rsplit('/', 1)[1]
        if t == 'package':
            e = free('embeddings', 'Microsoft_Excel_Worksheet_nov', 'xlsx')
            shutil.copy(os.path.join(DB, 'ppt/charts', x['Target']), os.path.join(DM, 'ppt/embeddings', e)); x = dict(x, Target=f'../embeddings/{e}')
        elif t in ('chartStyle', 'chartColorStyle'):
            stem = 'style' if t == 'chartStyle' else 'colors'; s = free('charts', stem, 'xml')
            shutil.copy(os.path.join(DB, 'ppt/charts', x['Target']), os.path.join(DM, 'ppt/charts', s)); override(f'/ppt/charts/{s}', CT[t]); x = dict(x, Target=s)
        else: raise SystemExit(f'chart rel {t}')
        out.append(x)
    write_rels(os.path.join(DM, 'ppt/charts/_rels', n + '.rels'), out)
    return n
def import_slide(src_target):
    src = os.path.join(DB, 'ppt', src_target); srel = os.path.join(DB, 'ppt/slides/_rels', os.path.basename(src) + '.rels')
    n = free('slides', 'slide', 'xml'); shutil.copy(src, os.path.join(DM, 'ppt/slides', n)); override(f'/ppt/slides/{n}', CT['slide'])
    out = []
    for x in rels(srel):
        t = x['Type'].rsplit('/', 1)[1]; tgt = x['Target']; base = os.path.normpath(os.path.join(DB, 'ppt/slides', tgt))
        if t == 'slideLayout': x = dict(x, Target='../slideLayouts/' + LAY[lay_name(DB, os.path.basename(tgt))])
        elif t == 'oleObject': x = dict(x, Target='../embeddings/' + reuse_or_copy(base, 'embeddings', 'oleObject'))
        elif t == 'image': x = dict(x, Target='../media/' + reuse_or_copy(base, 'media', 'image'))
        elif t == 'tags':
            g = free('tags', 'tag', 'xml'); shutil.copy(base, os.path.join(DM, 'ppt/tags', g)); override(f'/ppt/tags/{g}', CT['tags']); x = dict(x, Target=f'../tags/{g}')
        elif t == 'chart': x = dict(x, Target='../charts/' + import_chart(os.path.basename(tgt)))
        elif t == 'notesSlide': continue
        else: raise SystemExit(f'slide rel {t}')
        out.append(x)
    write_rels(os.path.join(DM, 'ppt/slides/_rels', n + '.rels'), out)
    return 'slides/' + n
NEW = [MO[0], import_slide(BO[0]), MO[2], MO[3], import_slide(BO[1]), import_slide(BO[2]), MO[6], import_slide(BO[9]), MO[8]]
wr(os.path.join(DM, '[Content_Types].xml'), ct)
prp = os.path.join(DM, 'ppt/_rels/presentation.xml.rels'); pr = rels(prp)
tgt2id = {x['Target']: x['Id'] for x in pr}
ids = [int(i[3:]) for i in tgt2id.values() if i.startswith('rId')]
for t in NEW:
    if t not in tgt2id:
        k = max(ids) + 1; ids.append(k); tgt2id[t] = f'rId{k}'
        pr.append({'Id': f'rId{k}', 'Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide', 'Target': t})
write_rels(prp, pr)
px = rd(DM, 'ppt/presentation.xml')
old_ids = [int(i) for i in re.findall(r'<p:sldId id="(\d+)"', px)]; keep = dict(zip(MO, old_ids))
nxt = max(old_ids) + 1; lst = []
for t in NEW:
    if t in keep: lst.append(f'<p:sldId id="{keep[t]}" r:id="{tgt2id[t]}"/>')
    else: lst.append(f'<p:sldId id="{nxt}" r:id="{tgt2id[t]}"/>'); nxt += 1
px = re.sub(r'<p:sldIdLst>.*?</p:sldIdLst>', '<p:sldIdLst>' + ''.join(lst) + '</p:sldIdLst>', px, flags=re.S)
wr(os.path.join(DM, 'ppt/presentation.xml'), px)
subprocess.run([sys.executable, os.path.join(SKILL, 'clean.py'), DM], check=True, stdout=subprocess.DEVNULL)
TMP = os.path.join(W, 'stage.pptx')
with zipfile.ZipFile(TMP, 'w', zipfile.ZIP_DEFLATED) as z:
    for root, _, files in os.walk(DM):
        for f in files:
            p = os.path.join(root, f); a = os.path.relpath(p, DM)
            z.write(p, a)

# ======================= text edits (python-pptx)
p = Presentation(TMP); SL = list(p.slides); assert len(SL) == 9
def shape(sl, name): return [sh for sh in sl.shapes if sh.name == name][0]
def runs_of(sh): return [r for pa in sh.text_frame.paragraphs for r in pa.runs]
def para_text(pa, text):
    rs = pa.runs; rs[0].text = text
    for r in rs[1:]: r._r.getparent().remove(r._r)
log = []
def rep(sh, old, new):
    hit = [r for r in runs_of(sh) if r.text == old]; assert len(hit) == 1, (sh.name, old, [r.text for r in runs_of(sh)])
    hit[0].text = new; log.append((old, new))
# slide 1
s1 = SL[0]
rep(shape(s1, 'Текст 1'), 'Ноябрь 2026', 'Декабрь 2026'); rep(shape(s1, 'Текст 2'), 'MBR Октябрь 2026', 'MBR Ноябрь 2026')
# slide 3: non-RN AdTech for 11М
s3 = SL[2]; tb = shape(s3, 'TextBox 27')
r11 = sum(RT[:11]) / 1000
rep(tb, ' отдельно: ранее не включали и не передавали этот доход в составе выручки, EBITDA и триггеров: за 10М ',
    ' отдельно: ранее не включали и не передавали этот доход в составе выручки, EBITDA и триггеров: за 11М ')
rep(tb, '1,47 млрд руб.', f'{r11:.2f}'.replace('.', ',') + ' млрд руб. (ноябрь на уточнении)')
# slide 4: EBITDA cards
s4 = SL[3]
rep(shape(s4, 'TextBox 9'), 'млн руб.; не РН AdTech — доход AdTech, промаркированный не РН AdTech (сейчас в выручку, EBITDA и триггеры не входит)',
    'млн руб.; не РН AdTech — доход AdTech, промаркированный не РН AdTech (в выручку, EBITDA и триггеры не входит); ноябрь на уточнении')
def card(head_sh, head_old, head, wo, w, nr, e, bu, r):
    rep(shape(s4, head_sh), head_old, head)
    for nm, v in ((wo, e), (w, e + r)):
        pars = shape(s4, nm).text_frame.paragraphs; assert pars[0].text.startswith('EBITDA')
        para_text(pars[1], num(v)); para_text(pars[2], f'к BU {num(bu)}: {sgn(v - bu)} ({sgn((v / bu - 1) * 100)}%)')
    rs = runs_of(shape(s4, nr)); assert rs[0].text == 'Не РН AdTech: ' and len(rs) == 2; rs[1].text = sgn(r)
card('TextBox 11', 'Октябрь 2026', 'Ноябрь 2026', 'TextBox 12', 'TextBox 14', 'TextBox 15', EB['mACT'], EB['mBU'], RT[NOV])
card('TextBox 17', '10М 2026', '11М 2026', 'TextBox 18', 'TextBox 20', 'TextBox 21', EB['yACT'], EB['yBU'], sum(RT[:11]))
card('TextBox 23', 'Прогноз 2026 (10+2)', 'Прогноз 2026 (11+1)', 'TextBox 24', 'TextBox 26', 'TextBox 27', EB['FY'], EB['BU'], sum(RT))
# slide 7: revenue by direction (MBR format)
s7 = SL[6]
OCT, M11 = 9, range(11)
def numt(v):                                                                # table format: (123) for negatives, '-' for zero
    if abs(v) < 1e-9: return '-'
    n = int(abs(v) + 0.5); t = f'{n:,}'.replace(',', ' ')
    return f'({t})' if v < 0 and n else t
def share(v, tot):
    if abs(v) < 1e-9: return '-'
    x = round(v / tot * 100); return '<1%' if x == 0 else f'{x}%'
def put(cell, text):
    rs = [r for pa in cell.text_frame.paragraphs for r in pa.runs]
    if not rs:
        p_ = cell.text_frame.paragraphs[0]._p; r_ = etree.SubElement(p_, qn('a:r')); etree.SubElement(r_, qn('a:rPr')); etree.SubElement(r_, qn('a:t'))
        end = p_.find(qn('a:endParaRPr'))
        if end is not None: p_.remove(end); p_.append(end)
        rs = [r for pa in cell.text_frame.paragraphs for r in pa.runs]
    rs[0].text = text
    for r in rs[1:]: r._r.getparent().remove(r._r)
TB = {'Google Shape;326;p48': ('Выручка в PL AdTech, млн руб.', 'pl', ['APP', 'Instore digital', 'DMP+Online', 'DMP+Analytics', 'Кроссформатные пакеты',
                                                                     'POSM', 'Other', 'MIP и Magnit Market', 'М+ поставщики', 'Gross Revenue']),
      'Non-RN AdTech by direction': ('Не РН AdTech, млн руб.', 'nr', ['APP', 'Instore digital', 'DMP+Online', 'DMP+Analytics', 'Кроссформатные пакеты',
                                                                     'POSM', 'Other', 'MIP и Magnit Market', 'М+', 'Итого не РН AdTech']),
      'Total income by direction': ('Общий доход, млн руб.', 'tot', ['APP', 'Instore digital', 'DMP+Online', 'DMP+Analytics', 'Кроссформатные пакеты',
                                                                    'POSM', 'Other', 'MIP и Magnit Market', 'М+', 'Общий доход'])}
for nm, (head, kind, rows) in TB.items():
    t = shape(s7, nm).table
    assert [t.cell(0, c).text for c in range(6)] == [head, 'Сен 2026', 'Окт 2026', '', '10М 2026', 'Доля 10М'], nm
    assert [t.cell(r, 0).text for r in range(1, 11)] == rows, (nm, [t.cell(r, 0).text for r in range(1, 11)])
    for c, h in ((1, 'Окт 2026'), (2, 'Ноя 2026'), (4, '11М 2026'), (5, 'Доля 11М')): put(t.cell(0, c), h)
    tot11 = sum(dval(rows[-1], m, kind) for m in M11)
    for r, k in enumerate(rows, 1):
        v11 = sum(dval(k, m, kind) for m in M11)
        put(t.cell(r, 1), numt(dval(k, OCT, kind))); put(t.cell(r, 2), numt(dval(k, NOV, kind))); put(t.cell(r, 4), numt(v11))
        put(t.cell(r, 5), share(v11, tot11))
    assert abs(sum(sum(dval(k, m, kind) for m in M11) for k in rows[:-1]) - tot11) < 1e-6, nm
rep(shape(s7, 'Текст 1'), 'Фактическая выручка по направлениям октябрь и 10М', 'Фактическая выручка по направлениям ноябрь и 11М')
# chart Jan-Nov: APP, Instore digital, DMP, the rest; 'label' = invisible series carrying the month totals
C_ = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'; A_ = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
ch = shape(s7, 'Revenue by direction').chart; cs = ch._chartSpace
sers = cs.findall('.//' + C_ + 'ser')
assert [s_.find(C_ + 'tx').find('.//' + C_ + 'v').text for s_ in sers] == ['APP', 'Instore digital', 'DMP', 'Прочее и М+ поставщики', 'label']
MON = ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя']
VAL = [[dval('APP', m, 'pl') for m in M11], [dval('Instore digital', m, 'pl') for m in M11], [dval('DMP', m, 'pl') for m in M11]]
VAL.append([PL['Gross'][m] - VAL[0][m] - VAL[1][m] - VAL[2][m] for m in M11]); VAL.append([150] * 11)
def set_cache(cache, values):
    for pt in cache.findall(C_ + 'pt'): cache.remove(pt)
    cache.find(C_ + 'ptCount').set('val', str(len(values)))
    for i, v in enumerate(values):
        pt = etree.SubElement(cache, C_ + 'pt'); pt.set('idx', str(i)); etree.SubElement(pt, C_ + 'v').text = str(v)
for k, s_ in enumerate(sers):
    set_cache(s_.find(C_ + 'cat').find('.//' + C_ + 'strCache'), MON)
    set_cache(s_.find(C_ + 'val').find('.//' + C_ + 'numCache'), [round(v, 1) for v in VAL[k]])
    for f in s_.iter(C_ + 'f'):
        if re.fullmatch(r"Sheet1!\$[A-F]\$2:\$[A-F]\$11", f.text): f.text = f.text[:-2] + '12'
lb = sers[4].find(C_ + 'dLbls'); dl = lb.findall(C_ + 'dLbl'); assert [int(x.find(C_ + 'idx').get('val')) for x in dl] == list(range(10))
new = copy.deepcopy(dl[-1]); new.find(C_ + 'idx').set('val', '10')
for u in new.iter('{http://schemas.microsoft.com/office/drawing/2014/chart}uniqueId'): u.set('val', '{%s}' % str(uuid.uuid4()).upper())
dl[-1].addnext(new)
for i, x in enumerate(lb.findall(C_ + 'dLbl')): x.find('.//' + A_ + 't').text = num(PL['Gross'][i])
wbx = openpyxl.load_workbook(io.BytesIO(ch.part.chart_workbook.xlsx_part.blob)); ws = wbx.worksheets[0]
assert [ws.cell(1, j).value for j in range(2, 7)] == ['APP', 'Instore digital', 'DMP', 'Прочее и М+ поставщики', 'label']
for i, mo in enumerate(MON, 2):
    ws.cell(i, 1, mo)
    for k in range(5): ws.cell(i, k + 2, round(VAL[k][i - 2], 1))
bio = io.BytesIO(); wbx.save(bio); ch.part.chart_workbook.update_from_xlsx_blob(bio.getvalue())
# comment: November vs October by direction
cm = shape(s7, 'TextBox 25').text_frame.paragraphs
assert [pa.text[:8] for pa in cm] == ['Коммента', 'Октябрь:', 'Other +1', 'снижение']
g_o, g_n = PL['Gross'][OCT], PL['Gross'][NOV]
para_text(cm[1], f'Ноябрь: {num(g_n)} млн руб. ({sgn(g_n - g_o)} млн руб., {sgn((g_n / g_o - 1) * 100)}% к октябрю)')
ROWS7 = TB['Google Shape;326;p48'][2][:-1]
dd = sorted(((dval(k, NOV, 'pl') - dval(k, OCT, 'pl'), k) for k in ROWS7), reverse=True)
low = lambda k: 'кроссформатные пакеты' if k == 'Кроссформатные пакеты' else k            # mid-sentence
up = [f'{low(k)} {sgn(v)} млн руб.' for v, k in dd if round(v) > 0]
dn = [f'{low(k)} ({sgn(v)})' for v, k in sorted(dd) if round(v) < 0]
para_text(cm[2], ', '.join(up) + ';'); para_text(cm[3], 'снижение: ' + ', '.join(dn) + ' млн руб.')
rep(shape(s7, 'Rounded Rectangle 4'), '179 млн руб. в октябре, 1 472 млн руб. за 10М. ',
    f'{num(RT[NOV])} млн руб. в ноябре (на уточнении), {num(sum(RT[:11]))} млн руб. за 11М. ')
# language of every run, properties
for sl in p.slides:
    for sh in sl.shapes:
        tfs = [c.text_frame for row in sh.table.rows for c in row.cells] if sh.has_table else ([sh.text_frame] if sh.has_text_frame else [])
        for tf in tfs:
            for pa in tf.paragraphs:
                for ru in pa.runs:
                    if ru.text.strip(): ru._r.get_or_add_rPr().set('lang', lang(ru.text))
p.core_properties.author = ''; p.core_properties.last_modified_by = ''
p.save(OUT)
shutil.rmtree(W)
print(f"EBITDA Nov {EB['mACT']:.1f} (BU {EB['mBU']:.1f}), 11M {EB['yACT']:.1f} ({EB['yBU']:.1f}), year {EB['FY']:.1f} ({EB['BU']:.1f}); "
      f"non-RN Nov {RT[NOV]:.1f}, 11M {sum(RT[:11]):.1f}, year {sum(RT):.1f}")
for o, n in log: print('  ', o[:60], '->', n[:70])
print('saved', OUT)
