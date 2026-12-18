"""MBR AdTech: October deck (user's AdTech_MBR_Oct_2026_1) -> November 2026 (user, 18.12).

User: «похожие слайды бери из моей версии бизнес-ревью, остальное обнови по мастеру»; slide 7 (revenue by directions) is
replaced by the two revenue-by-direction slides of the review (without / with non-RN AdTech).
Slides of the result:
 1 title            - MBR slide 1: 'MBR Ноябрь 2026', date 'Декабрь 2026'
 2 KPI              - review slide 1 (as is)
 3 non-RN process   - MBR slide 3: non-RN AdTech for 11М from the master (November preliminary)
 4 EBITDA cards     - MBR slide 4: Ноябрь / 11М / 11+1 from Master_AT_Nov_v6 ('13 Для слайда' EBITDA, '12 Сегменты' 60-67 non-RN)
 5-6 PL month / YTD - review slides 2, 3 (as is)
 7-8 directions     - review slides 4, 5 (as is)
 9 revenue dynamics - review slide 10 (as is; replaces 'Обзор основных метрик')
10 super-commission - MBR slide 9 (as is: not in the master, November fact and December forecast already there)
Review slides are copied with their charts, embedded workbooks, think-cell tags and OLE parts; the layout is mapped by name.
Every text run gets the proofing language by its content (CLAUDE.md); author names removed from the properties.
Usage: python3 -I mbr_nov_2026.py MBR_OCT.pptx REVIEW_NOV.pptx MASTER_v6.xlsx OUT.pptx
"""
import sys, re, os, shutil, hashlib, tempfile, zipfile, subprocess, openpyxl
from pptx import Presentation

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
NEW = [MO[0], import_slide(BO[0]), MO[2], MO[3], import_slide(BO[1]), import_slide(BO[2]), import_slide(BO[3]), import_slide(BO[4]),
       import_slide(BO[9]), MO[8]]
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
p = Presentation(TMP); SL = list(p.slides); assert len(SL) == 10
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
