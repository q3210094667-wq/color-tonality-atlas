# -*- coding: utf-8 -*-
"""从 PDF 反查页码，写 00_数据/页码.json"""
import os, re, json, sys
import pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
BOOK = os.environ.get('CTA_BOOK') or os.path.join(
    os.path.dirname(HERE), 'books', 'film')
DATA = os.path.join(BOOK, '00_数据')
PDF = sys.argv[1] if len(sys.argv) > 1 else os.path.join(BOOK, '画册_影片片单.pdf')

GROUPS = ['配色结构', '影调', '色温与白平衡', '电影调色', '经典配色', '季节与时间色',
          '色彩心理', '特殊色彩处理', '色彩理论', '地域色彩', '年代色彩',
          '配色比例与模板', '肤色与还原']

doc = pymupdf.open(PDF)
groups, index = {}, {}

for i in range(doc.page_count):
    pg = doc[i]
    pno = i + 1
    # 顶部区域文本（页码 y 坐标 < 200）
    head = []
    for b in pg.get_text('blocks'):
        if b[1] < 200:
            head.append((b[1], b[4].strip()))
    head.sort()
    joined = '\n'.join(t for _, t in head)

    m3 = None
    for y, t in head:
        if 20 < y < 140 and re.match(r'^(\d{3})[\s\u3000]', t):
            m3 = t[:3]
            break
    if m3:
        index[m3] = pno
        continue

    gi = None
    for y, t in head:
        mm = re.fullmatch(r'第\s*(\d+)\s*组', t)
        if mm:
            gi = int(mm.group(1))
            break
    if gi and 1 <= gi <= 13:
        groups[GROUPS[gi - 1]] = pno
        index['g%02d' % gi] = pno
        continue

    for key, pat in (('apx1', '附录一'), ('apx2', '附录二'), ('apx3', '附录三'), ('refs', '参考文献')):
        if pat in joined:
            index[key] = pno
            break
    else:
        if '目　录' in joined or joined.startswith('目'):
            index['toc'] = pno
        elif '导　读' in joined or '导读' in joined[:60]:
            index['guide'] = pno
        elif '编　例' in joined or '编例' in joined[:60]:
            index['bianli'] = pno

out = {'groups': groups, 'index': index}
with open(os.path.join(DATA, '页码.json'), 'w', encoding='utf-8') as f:
    json.dump(out, f, ensure_ascii=False, indent=1)
print('pages', doc.page_count)
print('groups', groups)
print('index keys', len(index), {k: index[k] for k in list(index)[:6]})
missing = [k for k in ['g%02d' % i for i in range(1, 14)] + ['%03d' % n for n in range(1, 129)] if k not in index]
print('missing', missing)
doc.close()
