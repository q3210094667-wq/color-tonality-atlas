# -*- coding: utf-8 -*-
"""页码闭环第一遍：从导出的 PDF 里读出各锚点所在页，写 00_数据/页码.json。

按坐标取「标题区」（页面上部）的文本判断，避免正文与索引里的「参见 001」误命中。
锚点两类：
  groups —— 13 个组的扉页（目录里显示组页码）
  index  —— 导读、编例、图谱、术语、三套索引、参考文献，以及 001–128 每条所在页
"""
import io, json, os, re
import pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
BOOK = os.environ.get('CTA_BOOK') or os.path.join(
    os.path.dirname(HERE), 'books', 'color')
PDF = os.path.join(BOOK, '画册_色彩与影调.pdf')
OUT = os.path.join(BOOK, '00_数据', '页码.json')

RUN = '色彩与影调 · 128 组配色原理与调色配方'

SPECIAL = [
    ('guide', '导　读'),
    ('bianli', '编　例'),
    ('spectrum', '色　彩　图　谱'),
    ('terms', '术　语　表'),
    ('idx0', '色值索引'),
    ('idx1', '条目索引'),
    ('idx2', '西文索引'),
    ('refs', '参考文献与检索入口'),
]

GROUPS = ['配色结构', '影调', '色温与白平衡', '电影调色', '经典配色', '季节与时间色',
          '色彩心理', '特殊色彩处理', '色彩理论', '地域色彩', '年代色彩',
          '配色比例与模板', '肤色与还原']


def top_text(page, ymax):
    out = []
    for b in page.get_text('blocks'):
        x0, y0, x1, y1, txt = b[0], b[1], b[2], b[3], b[4]
        if y0 < ymax:
            out.append((y0, txt.strip()))
    out.sort()
    return '\n'.join(t for _, t in out)


def main():
    doc = pymupdf.open(PDF)
    groups, index = {}, {}
    for i in range(doc.page_count):
        page = doc[i]
        p = i + 1
        head = top_text(page, 150).replace(RUN, '')
        lines = [l.strip() for l in head.split('\n') if l.strip()]
        for g in GROUPS:
            if g in lines[:3] and g not in groups:
                groups[g] = p
                index['g%02d' % (GROUPS.index(g) + 1)] = p
        for key, mark in SPECIAL:
            if mark in head and key not in index:
                index[key] = p
        m = re.match(r'\s*(\d{3})　', head)
        if m and m.group(1) not in index:
            index[m.group(1)] = p
    json.dump({'groups': groups, 'index': index}, io.open(OUT, 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)
    miss = [k for k, _ in SPECIAL if k not in index]
    miss += [g for g in GROUPS if g not in groups]
    miss += [('%03d' % k) for k in range(1, 129) if ('%03d' % k) not in index]
    print('组', len(groups), '/ 13；索引项', len(index), '；缺', len(miss))
    if miss:
        print('缺:', miss[:20])


main()
