# -*- coding: utf-8 -*-
"""挂 PDF 书签大纲与文档元数据（《影片片单》）。

页码取自 00_数据/页码.json（两遍闭环的第二遍结果），与目录、索引用的是同一份。
"""
import glob, io, json, os
import pymupdf

HERE = os.path.dirname(os.path.abspath(__file__))
BOOK = os.environ.get('CTA_BOOK') or os.path.join(
    os.path.dirname(HERE), 'books', 'film')
PDF = os.path.join(BOOK, '画册_影片片单.pdf')
PAGEMAP = os.path.join(BOOK, '00_数据', '页码.json')
DATA = os.path.join(BOOK, '00_数据')

GROUPS = ['配色结构', '影调', '色温与白平衡', '电影调色', '经典配色', '季节与时间色',
          '色彩心理', '特殊色彩处理', '色彩理论', '地域色彩', '年代色彩',
          '配色比例与模板', '肤色与还原']


def load_items():
    items = []
    for fp in sorted(glob.glob(os.path.join(DATA, '影片数据_*.py'))):
        ns = {}
        with io.open(fp, encoding='utf-8') as f:
            exec(compile(f.read(), fp, 'exec'), ns)
        items.extend(ns['ITEMS'])
    return items


def main():
    raw = json.load(io.open(PAGEMAP, encoding='utf-8'))
    pm, im = raw['groups'], raw['index']
    items = load_items()

    toc = [[1, '封面', 1]]
    for label, key in (('导读：这是一本什么书', 'guide'), ('编例：怎么读一条', 'bianli'),
                       ('目录', 'toc')):
        if key in im:
            toc.append([1, label, im[key]])

    for gi, g in enumerate(GROUPS, 1):
        if g not in pm:
            continue
        toc.append([1, '第 %d 组　%s' % (gi, g), pm[g]])
        for it in items:
            if it['grp'] == g and it['no'] in im:
                toc.append([2, '%s　%s（%s）' % (it['no'], it['cn'], it['film']['cn']), im[it['no']]])

    for label, key in (('附录一　导演索引', 'apx1'), ('附录二　按年代检索', 'apx2'),
                       ('附录三　片名总索引', 'apx3'), ('参考文献', 'refs')):
        if key in im:
            toc.append([1, label, im[key]])

    doc = pymupdf.open(PDF)
    doc.set_toc(toc)
    doc.set_metadata({
        'title': '影片片单：与《色彩与影调》128 条对应的经典影片',
        'author': '本书编写组',
        'subject': '配色结构 · 影调 · 色温与白平衡 · 电影调色 · 经典配色 · 色彩心理 · 地域与年代色彩 · 肤色与还原',
        'keywords': '电影,色彩,调色,影调,配色,片单,图鉴',
        'creator': '本书编写组（排版脚本 排版_影片.py）',
        'producer': 'LibreOffice + PyMuPDF',
    })
    tmp = PDF + '.tmp'
    doc.save(tmp, deflate=True, garbage=3)
    doc.close()
    os.replace(tmp, PDF)
    print('书签 %d 条 →' % len(toc), PDF)


main()
