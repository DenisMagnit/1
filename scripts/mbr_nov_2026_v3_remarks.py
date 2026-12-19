"""MBR ноябрь 2026, user's v2 -> v3: remark that November non-RN AdTech income is still being specified, where the deck does not say
it yet (user, 19.12: «добавь ремарки, что выручка промаркированная не на РН AdTech за ноябрь ещё на уточнении (если где-то не указано)»).

Slides with November non-RN AdTech and the remark already there (not changed): 3 (process, '(ноябрь на уточнении)'), 4 (EBITDA cards,
subtitle), 5 and 6 (PL month / 11М, footnotes), 7 (directions, footnote). Added: slide 8 'Динамика выручки' - the year's non-RN
AdTech (1 767 млн руб.) includes November. Nothing else is touched; author names removed from the properties.
Usage: python3 -I mbr_nov_2026_v3_remarks.py IN.pptx OUT.pptx
"""
import sys, re
from pptx import Presentation

IN, OUT = sys.argv[1:3]
p = Presentation(IN); SL = list(p.slides); assert len(SL) == 14
lang = lambda t: 'ru-RU' if re.search('[А-Яа-яЁё]', t) else 'en-US'
# the remark is already on these slides
HAVE = {3: 'за 11М = 1,63 млрд руб. (ноябрь на уточнении)', 4: 'ноябрь на уточнении', 5: 'данные на уточнении', 6: 'ноябрь на уточнении',
        7: '145 млн руб. в ноябре (на уточнении)'}
text = lambda sl: '\n'.join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame)
for n, t in HAVE.items(): assert t in text(SL[n - 1]), (n, t)
# slide 8: add the remark
OLD = 'Доход, промаркированный не РН AdTech (1 767 млн руб.), в выручку не входит'
NEW = 'Доход, промаркированный не РН AdTech (1 767 млн руб.; ноябрь на уточнении), в выручку не входит'
s8 = SL[7]; assert text(s8).startswith('Динамика выручки') or 'Динамика выручки' in text(s8)
hit = [r for sh in s8.shapes if sh.has_text_frame for pa in sh.text_frame.paragraphs for r in pa.runs if r.text == OLD]
assert len(hit) == 1; hit[0].text = NEW; hit[0]._r.get_or_add_rPr().set('lang', lang(NEW))
# no other mention of non-RN AdTech without the remark
for i, sl in enumerate(SL, 1):
    if i in HAVE or i == 8: continue
    assert not re.search(r'не (на )?РН AdTech', text(sl)), i
p.core_properties.author = ''; p.core_properties.last_modified_by = ''
p.save(OUT)
print('slide 8:', NEW); print('saved', OUT)
