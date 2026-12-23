# -*- coding: utf-8 -*-
"""挂 PDF 书签大纲与文档元数据（第二册色彩与影调）。

页码取自 00_数据/页码.json（两遍闭环的第二遍结果），与目录、索引用的是同一份。
"""
import io, json, os
import pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
BOOK = os.environ.get('CTA_BOOK') or os.path.join(
    os.path.dirname(HERE), 'books', 'color')
PDF = os.path.join(BOOK, '画册_色彩与影调.pdf')
PAGEMAP = os.path.join(BOOK, '00_数据', '页码.json')
ITEMS = os.path.join(BOOK, '00_数据', '条目.tsv')

GROUPS = ['配色结构', '影调', '色温与白平衡', '电影调色', '经典配色', '季节与时间色',
          '色彩心理', '特殊色彩处理', '色彩理论', '地域色彩', '年代色彩',
          '配色比例与模板', '肤色与还原']


def main():
    raw = json.load(io.open(PAGEMAP, encoding='utf-8'))
    pm, im = raw['groups'], raw['index']

    items = {}
    with io.open(ITEMS, encoding='utf-8') as f:
        for l in f:
            a = l.rstrip('\n').split('\t')
            if len(a) >= 4:
                items[a[0]] = (a[2], a[3])

    toc = [[1, '封面', 1]]
    for label, key in (('导读（怎样用这本书）', 'guide'), ('编例', 'bianli')):
        if key in im:
            toc.append([1, label, im[key]])
    if 'spectrum' in im:
        toc.append([1, '色彩图谱（按色相归档）', im['spectrum']])

    for gi, g in enumerate(GROUPS, 1):
        if g not in pm:
            continue
        toc.append([1, '第 %d 组　%s' % (gi, g), pm[g]])
        for no in sorted(items):
            grp, cn = items[no]
            if grp == g and no in im:
                toc.append([2, '%s　%s' % (no, cn), im[no]])

    for label, key in (('术语表', 'terms'), ('色值索引', 'idx0'),
                       ('条目索引', 'idx1'), ('西文索引', 'idx2'),
                       ('参考文献与检索入口', 'refs')):
        if key in im:
            toc.append([1, label, im[key]])

    doc = pymupdf.open(PDF)
    doc.set_toc(toc)
    doc.set_metadata({
        'title': '色彩与影调：128 组配色原理、影调与调色配方的逐条图释',
        'author': '本书编写组',
        'subject': '配色原理 · 影调 · 色温与白平衡 · 电影调色 · 肤色与还原',
        'keywords': '色彩设计,配色,影调,调色,色温,白平衡,色卡,HSL,图鉴',
        'creator': '本书编写组（排版脚本 排版_色彩.py）',
        'producer': 'LibreOffice + PyMuPDF',
    })
    tmp = PDF + '.tmp'
    doc.save(tmp, deflate=True, garbage=3)
    doc.close()
    os.replace(tmp, PDF)
    print('书签 %d 条 →' % len(toc), PDF)


main()
