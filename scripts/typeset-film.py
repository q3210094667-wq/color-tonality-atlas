# -*- coding: utf-8 -*-
"""影片片单：与《色彩与影调》128 条一一对应的经典影片 —— A4 一页一片排版。

版式与《色彩与影调》同规格（A4 210×297，页边距 1.9/1.8/2.0，一条一页不跨页，
两遍页码闭环，PDF 挂书签与元数据）。本册没有剧照（版权原因，也不拿截图充数），
版面靠「条目号 + 主片信息 + 引语 + 色彩坐标 + 正文 + 三处看点 + 同调参考」立住。

用法：
  python 排版_影片.py
输出：影片片单\\画册_影片片单.docx
"""
import glob, importlib.util, json, os

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
BOOK = os.environ.get('CTA_BOOK') or os.path.join(
    os.path.dirname(HERE), 'books', 'film')
DATA = os.path.join(BOOK, '00_数据')
OUT = os.path.join(BOOK, '画册_影片片单.docx')
PAGEMAP = os.path.join(DATA, '页码.json')
SRC_PAGEMAP = os.path.join(os.path.dirname(BOOK), '色彩与影调', '00_数据', '页码.json')

WINE = RGBColor(0x6D, 0x28, 0x2A)
INK = RGBColor(0x1E, 0x1E, 0x1E)
GREY = RGBColor(0x55, 0x55, 0x55)
LGREY = RGBColor(0x8A, 0x8A, 0x8A)
RULE = 'C6B4B4'

TITLE = '影片片单'
SUBTITLE = '与《色彩与影调》128 条对应的经典影片'

GROUPS = [
    ('配色结构', 1, 12), ('影调', 13, 20), ('色温与白平衡', 21, 28),
    ('电影调色', 29, 44), ('经典配色', 45, 58), ('季节与时间色', 59, 66),
    ('色彩心理', 67, 76), ('特殊色彩处理', 77, 84), ('色彩理论', 85, 96),
    ('地域色彩', 97, 104), ('年代色彩', 105, 112), ('配色比例与模板', 113, 120),
    ('肤色与还原', 121, 128),
]


# ---------------------------------------------------------------- 数据

def load_items():
    items = []
    for f in sorted(glob.glob(os.path.join(DATA, '影片数据_*.py'))):
        spec = importlib.util.spec_from_file_location(
            'fdata_' + os.path.basename(f)[:-3], f)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        items.extend(mod.ITEMS)
    items.sort(key=lambda x: x['no'])
    return items


def load_notes():
    """组导言：{组名: 文本}"""
    p = os.path.join(DATA, '组导言.py')
    if not os.path.exists(p):
        return {}
    spec = importlib.util.spec_from_file_location('notes', p)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.NOTES


# ---------------------------------------------------------------- docx 基件

def set_font(run, name='思源宋体 CN', size=9, bold=False, color=None, italic=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color
    run._element.rPr.rFonts.set(qn('w:eastAsia'), name)


def no_borders(tbl):
    tblPr = tbl._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement('w:%s' % edge)
        el.set(qn('w:val'), 'none')
        b.append(el)
    tblPr.append(b)


def fixed(tbl, widths, cellmar_right=0, cellmar_left=0):
    tbl.autofit = False
    tblPr = tbl._tbl.tblPr
    lay = OxmlElement('w:tblLayout')
    lay.set(qn('w:type'), 'fixed')
    tblPr.append(lay)
    tw = OxmlElement('w:tblW')
    tw.set(qn('w:type'), 'dxa')
    tw.set(qn('w:w'), str(sum(int(w.twips) for w in widths)))
    tblPr.append(tw)
    ind = OxmlElement('w:tblInd')
    ind.set(qn('w:type'), 'dxa')
    ind.set(qn('w:w'), '0')
    tblPr.append(ind)
    mar = OxmlElement('w:tblCellMar')
    for side, val in (('left', cellmar_left), ('right', cellmar_right)):
        el = OxmlElement('w:%s' % side)
        el.set(qn('w:w'), str(int(Cm(val).twips)))
        el.set(qn('w:type'), 'dxa')
        mar.append(el)
    tblPr.append(mar)
    for gc, w in zip(tbl._tbl.tblGrid.findall(qn('w:gridCol')), widths):
        gc.set(qn('w:w'), str(int(w.twips)))
    for row in tbl.rows:
        for c, w in zip(row.cells, widths):
            c.width = w


def row_height(row, cm, rule='atLeast'):
    trPr = row._tr.get_or_add_trPr()
    h = OxmlElement('w:trHeight')
    h.set(qn('w:val'), str(int(Cm(cm).twips)))
    h.set(qn('w:hRule'), rule)
    trPr.append(h)
    trPr.append(OxmlElement('w:cantSplit'))


def left_bar(p, color=RULE, sz='6'):
    pPr = p._p.get_or_add_pPr()
    b = OxmlElement('w:pBdr')
    el = OxmlElement('w:left')
    el.set(qn('w:val'), 'single')
    el.set(qn('w:sz'), sz)
    el.set(qn('w:space'), '8')
    el.set(qn('w:color'), color)
    b.append(el)
    pPr.append(b)


def top_rule(p, color=RULE, sz='4'):
    pPr = p._p.get_or_add_pPr()
    b = OxmlElement('w:pBdr')
    top = OxmlElement('w:top')
    top.set(qn('w:val'), 'single')
    top.set(qn('w:sz'), sz)
    top.set(qn('w:space'), '6')
    top.set(qn('w:color'), color)
    b.append(top)
    pPr.append(b)


def bottom_rule(p, color=RULE, sz='4'):
    pPr = p._p.get_or_add_pPr()
    b = OxmlElement('w:pBdr')
    el = OxmlElement('w:bottom')
    el.set(qn('w:val'), 'single')
    el.set(qn('w:sz'), sz)
    el.set(qn('w:space'), '4')
    el.set(qn('w:color'), color)
    b.append(el)
    pPr.append(b)


_BM = [9000]


def bookmark(p, name):
    _BM[0] += 1
    i = str(_BM[0])
    s = OxmlElement('w:bookmarkStart')
    s.set(qn('w:id'), i)
    s.set(qn('w:name'), name)
    e = OxmlElement('w:bookmarkEnd')
    e.set(qn('w:id'), i)
    p._p.insert(1 if p._p.pPr is not None else 0, s)
    p._p.append(e)


def _run(text, font='思源宋体 CN', size=9, bold=False, color=INK, italic=False):
    r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts')
    rf.set(qn('w:ascii'), font)
    rf.set(qn('w:hAnsi'), font)
    rf.set(qn('w:eastAsia'), font)
    rPr.append(rf)
    if bold:
        rPr.append(OxmlElement('w:b'))
    if italic:
        rPr.append(OxmlElement('w:i'))
    c = OxmlElement('w:color')
    c.set(qn('w:val'), str(color))
    rPr.append(c)
    s = OxmlElement('w:sz')
    s.set(qn('w:val'), str(int(round(size * 2))))
    rPr.append(s)
    sc = OxmlElement('w:szCs')
    sc.set(qn('w:val'), str(int(round(size * 2))))
    rPr.append(sc)
    r.append(rPr)
    if text is None:
        r.append(OxmlElement('w:tab'))
    elif text:
        t = OxmlElement('w:t')
        t.text = text
        t.set(qn('xml:space'), 'preserve')
        r.append(t)
    return r


def link(p, anchor, runs):
    hl = OxmlElement('w:hyperlink')
    hl.set(qn('w:anchor'), anchor)
    hl.set(qn('w:history'), '1')
    for item in runs:
        hl.append(_run(*item))
    p._p.append(hl)


def dots(p, pos=9250):
    pPr = p._p.get_or_add_pPr()
    tabs = OxmlElement('w:tabs')
    tab = OxmlElement('w:tab')
    tab.set(qn('w:val'), 'right')
    tab.set(qn('w:leader'), 'dot')
    tab.set(qn('w:pos'), str(pos))
    tabs.append(tab)
    pPr.append(tabs)


def para(doc, text='', name='思源宋体 CN', size=9.8, bold=False, color=INK,
         align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=4, line=1.72,
         indent=0.0, italic=False):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = Pt(size * 1.14 * line)
    if indent:
        p.paragraph_format.first_line_indent = Cm(indent)
    if text:
        set_font(p.add_run(text), name, size, bold, color, italic)
    return p


# ---------------------------------------------------------------- 条目页

def head_block(doc, it, spage, gidx):
    p = doc.add_paragraph()
    first = p
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(4)
    pf.space_after = Pt(3)
    pf.line_spacing = Pt(30)
    set_font(p.add_run(it['no']), '思源宋体 CN', 26, True, WINE)
    set_font(p.add_run('　'), '思源宋体 CN', 12)
    set_font(p.add_run(it['cn']), '思源宋体 CN', 18, True, INK)
    set_font(p.add_run('　' + it['en']), '思源宋体 CN', 9, False, LGREY, True)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(9)
    p.paragraph_format.line_spacing = Pt(10)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(17.0), WD_TAB_ALIGNMENT.RIGHT)
    set_font(p.add_run('第 %d 组　%s' % (gidx, it['grp'])),
             '思源宋体 CN', 7.8, False, LGREY)
    set_font(p.add_run('\t'), '思源宋体 CN', 7.8, False, LGREY)
    set_font(p.add_run('对照《色彩与影调》P.%03d' % spage), '思源宋体 CN', 7.8, False, LGREY)
    top_rule(p)
    return first


def film_block(doc, it):
    f = it['film']
    p = para(doc, '主　片', size=7.4, color=WINE, before=4, after=1,
             align=WD_ALIGN_PARAGRAPH.LEFT, line=1.2)
    for r in p.runs:
        r.font.bold = True

    p = para(doc, f['cn'], size=15.5, bold=True, after=1,
             align=WD_ALIGN_PARAGRAPH.LEFT, line=1.25)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = Pt(13)
    set_font(p.add_run(f['en']), '思源宋体 CN', 9.6, False, GREY, True)
    tail = '　｜　'.join([x for x in (f.get('year', ''), f.get('country', '')) if x])
    if tail:
        set_font(p.add_run('　' + tail), '思源宋体 CN', 9.2, False, GREY)

    crew = []
    if f.get('dir'):
        crew.append('导演　' + f['dir'])
    if f.get('dp'):
        crew.append('摄影　' + f['dp'])
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = Pt(12)
    set_font(p.add_run('　·　'.join(crew)), '思源宋体 CN', 8.4, False, GREY)
    if f.get('craft'):
        p2 = doc.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(6)
        p2.paragraph_format.line_spacing = Pt(12)
        set_font(p2.add_run('色彩工艺　' + f['craft']), '思源宋体 CN', 8.4, False, GREY)


def lead_block(doc, it):
    p = para(doc, it['lead'], name='楷体', size=11.2, color=WINE,
             before=3, after=9, line=1.55)
    p.paragraph_format.left_indent = Cm(0.55)
    p.paragraph_format.right_indent = Cm(0.3)
    left_bar(p, 'D8C6C6', '8')


def body_block(doc, it):
    for s in it['body']:
        para(doc, s, size=9.3, indent=0.66, after=6, line=1.72)


def coord_block(doc, it):
    p = para(doc, '色　彩　坐　标', size=7.4, bold=True, color=WINE,
             before=5, after=3, align=WD_ALIGN_PARAGRAPH.LEFT, line=1.2)
    tbl = doc.add_table(rows=len(it['read']), cols=2)
    no_borders(tbl)
    fixed(tbl, [Cm(2.5), Cm(14.5)])
    for i, (k, v) in enumerate(it['read']):
        row = tbl.rows[i]
        if i == 0:
            c0 = row.cells[0].paragraphs[0]
            c0.paragraph_format.space_before = Pt(1)
        for cell, txt, sz, col, bold in ((row.cells[0], k, 8.6, LGREY, False),
                                         (row.cells[1], v, 9.7, INK, False)):
            pp = cell.paragraphs[0]
            pp.paragraph_format.space_before = Pt(1)
            pp.paragraph_format.space_after = Pt(1)
            pp.paragraph_format.line_spacing = Pt(15.2)
            set_font(pp.add_run(txt), '思源宋体 CN', sz, bold, col)


def look_block(doc, it):
    p = para(doc, '三　处　看　点', size=7.4, bold=True, color=WINE,
             before=12, after=3, align=WD_ALIGN_PARAGRAPH.LEFT, line=1.2)
    for i, s in enumerate(it['look']):
        pp = doc.add_paragraph()
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pp.paragraph_format.space_before = Pt(0)
        pp.paragraph_format.space_after = Pt(2)
        pp.paragraph_format.line_spacing = Pt(8.7 * 1.14 * 1.55)
        pp.paragraph_format.left_indent = Cm(0.95)
        pp.paragraph_format.first_line_indent = Cm(-0.95)
        set_font(pp.add_run('%02d　' % (i + 1)), '思源宋体 CN', 8.0, True, WINE)
        set_font(pp.add_run(s), '思源宋体 CN', 8.7, False, INK)


def ref_block(doc, it):
    p = para(doc, '同　调　参　考', size=7.4, bold=True, color=WINE,
             before=8, after=2, align=WD_ALIGN_PARAGRAPH.LEFT, line=1.2)
    for r in it['ref']:
        pp = doc.add_paragraph()
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pp.paragraph_format.space_before = Pt(0)
        pp.paragraph_format.space_after = Pt(2)
        pp.paragraph_format.line_spacing = Pt(8.7 * 1.14 * 1.48)
        pp.paragraph_format.left_indent = Cm(0.95)
        pp.paragraph_format.first_line_indent = Cm(-0.95)
        set_font(pp.add_run('▪　'), '思源宋体 CN', 7.0, False, WINE)
        set_font(pp.add_run('《%s》' % r['cn']), '思源宋体 CN', 9.0, True, INK)
        set_font(pp.add_run('（%s, %s，%s）' % (r['en'], r['year'], r['dir'])),
                 '思源宋体 CN', 8.0, False, GREY)
        set_font(pp.add_run('　' + r['why']), '思源宋体 CN', 8.8, False, INK)


FRAMES = os.path.join(DATA, '画面')


def frame_block(doc, it):
    """条目页顶部的原片画面（已按 17:5.4 裁好，缺图则跳过）。"""
    fp = os.path.join(FRAMES, '%s.jpg' % it['no'])
    if not os.path.exists(fp):
        return False
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.0
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.add_run().add_picture(fp, width=Cm(16.5), height=Cm(5.24))
    return True


def entry(doc, it, spage, gidx, newpage=False):
    p0 = head_block(doc, it, spage, gidx)
    if newpage and p0 is not None:
        p0.paragraph_format.page_break_before = True
    film_block(doc, it)
    frame_block(doc, it)
    lead_block(doc, it)
    body_block(doc, it)
    coord_block(doc, it)
    look_block(doc, it)
    ref_block(doc, it)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = Pt(1)


# ---------------------------------------------------------------- 组扉页

def divider(doc, gname, items, note, idx):
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = True
    p.paragraph_format.space_before = Pt(60)
    p.paragraph_format.space_after = Pt(6)
    set_font(p.add_run('第 %d 组' % idx), '思源宋体 CN', 8.6, False, LGREY)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    set_font(p.add_run(gname), '思源宋体 CN', 28, True, INK)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(10)
    p.paragraph_format.line_spacing = Pt(12)
    set_font(p.add_run('%03d – %03d　共 %d 条　·　%d 部主片' %
                       (int(items[0]['no']), int(items[-1]['no']), len(items), len(items))),
             '思源宋体 CN', 9, False, WINE)
    top_rule(p)
    if note:
        for s in note.split('\n'):
            if s.strip():
                para(doc, s.strip(), size=9.8, indent=0.66, after=7, line=1.75)
    # 本组片目一览（条数少的组把行距放大，避免页底大片空）
    n = len(items)
    lk = 2.45 if n <= 8 else (2.10 if n <= 10 else 1.85)
    gap = 9 if n <= 8 else (7 if n <= 10 else 4)
    p = para(doc, '本　组　片　目', size=7.4, bold=True, color=WINE,
             before=12, after=4, align=WD_ALIGN_PARAGRAPH.LEFT, line=1.2)
    for it in items:
        pp = doc.add_paragraph()
        pp.paragraph_format.space_before = Pt(0)
        pp.paragraph_format.space_after = Pt(gap)
        pp.paragraph_format.line_spacing = Pt(9.2 * 1.14 * lk)
        pp.paragraph_format.left_indent = Cm(1.75)
        pp.paragraph_format.first_line_indent = Cm(-1.75)
        set_font(pp.add_run(it['no'] + '　'), '思源宋体 CN', 8.6, False, LGREY)
        set_font(pp.add_run(it['cn'] + '　'), '思源宋体 CN', 9.2, True, INK)
        set_font(pp.add_run('《%s》' % it['film']['cn']), '思源宋体 CN', 9.2, False, INK)
        set_font(pp.add_run('（%s, %s）' % (it['film']['en'], it['film']['year'])),
                 '思源宋体 CN', 8.0, False, GREY)


# ---------------------------------------------------------------- 前置页

def title_page(doc):
    for _ in range(3):
        doc.add_paragraph()
    p = para(doc, TITLE, size=44, bold=True, color=INK, after=6,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.2)
    p = para(doc, SUBTITLE, size=12.5, color=GREY, after=2,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.6)
    p = para(doc, '128 部主片 · 256 部同调参考 · 逐部介绍', size=9.6, color=LGREY,
             after=0, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.8)
    for _ in range(6):
        doc.add_paragraph()
    p = para(doc, '本　书　编　写　组', size=10, color=GREY,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5)


def copyright_page(doc):
    for _ in range(14):
        doc.add_paragraph()
    lines = [
        ('影片片单：与《色彩与影调》128 条对应的经典影片', 9.2, INK),
        ('', 6, INK),
        ('本书编写组　编', 9.0, GREY),
        ('', 6, INK),
        ('与《色彩与影调：128 组配色原理、影调与调色配方的逐条图释》配套使用。', 8.8, GREY),
        ('每一条对应一部主片，逐部介绍其色彩方案；另附两部同调参考，只标片名、年份与导演。', 8.8, GREY),
        ('片名以中文通用译名为主，括注原文名；年份取首次公映年份。', 8.8, GREY),
        ('本书不收录剧照。影片画面的色彩判断来自成片本身，读者应回到影片中核对。', 8.8, GREY),
        ('', 6, INK),
        ('内部资料　·　随册发行　·　不作商用', 8.6, LGREY),
    ]
    for txt, sz, col in lines:
        p = para(doc, txt, size=sz, color=col, after=2,
                 align=WD_ALIGN_PARAGRAPH.LEFT, line=1.7)


def daodu_section(doc):
    p = para(doc, '导　读', size=17, bold=True, after=4, line=1.4)
    top_rule(p)
    txt = [
        '这本片单不是影史榜单，也不是「必看百部」。它是一本对照手册：左边是《色彩与影调》里的一条色彩原理，右边是一部把这条原理用到了极致的片子。128 条，128 部主片，每部一段介绍——讲它是什么片子、颜色是怎么做出来的、以及它为什么正好落在这条原理上。',
        '选片的标准有三条，缺一不可。其一，色彩在这部片子里承担叙事，而不只是好看：把颜色换掉，故事会变。其二，手段可指认：是布光、是滤镜、是冲印工艺、是数字中间片，还是美术与服装的整体控制，说得出具体环节。其三，成片本身经得起反复看，隔十年再看，颜色仍然站得住。',
        '所以你会看到一些反复被引用的名字——斯托拉罗、阿尔门德罗斯、迪金斯、杜可风、卡明斯基——也会看到动画、黑白片、默片和低成本片。判断标准不是预算，是颜色有没有被当作语言使用。',
        '每条的结构是固定的：先是主片信息（原名、年份、导演、摄影、色彩工艺），然后一句引语点出该片的色彩主张，接着三段正文讲影片、讲做法、讲它与本条的关系，再往下是「色彩坐标」四行（底色、强调、明暗、手法），最后是「三处看点」和「同调参考」。三处看点是可以直接去找的画面，同调参考是同一色彩思路的另外两部片子。',
        '关于准确性：影片信息以公开资料为准；摄影指导只在该片署名的前提下标注，动画片不标摄影。色彩判断是编者的读解，不是片方的设计说明——真正权威的版本永远是影片本身。',
    ]
    for s in txt:
        para(doc, s, size=9.8, indent=0.66, after=7, line=1.78)


def bianli_section(doc):
    p = para(doc, '编　例', size=17, bold=True, after=4, line=1.4)
    top_rule(p)
    rows = [
        ('条目号', '与《色彩与影调》的 128 条一一对应（001–128），组次、组名、条目名完全沿用，便于两册对读。'),
        ('主片', '每条一部。片名用中文通用译名，括注原文名；年份取首次公映年份；国别取主要出品国。'),
        ('导演 / 摄影', '联合执导以「/」并列。摄影指导仅在该片有明确署名时标注；动画长片不标摄影，改标美术或色彩设计。'),
        ('色彩工艺', '指该片色彩得以成立的技术环节：胶片型号与冲印工艺、滤镜、布光方案、数字中间片调色、动画上色流程等。'),
        ('引语', '一句编者拟的色彩主张，不是影片台词，也不是导演原话的转述。'),
        ('正文', '三段：影片是什么 / 颜色怎么做出来 / 它与本条原理的关系。'),
        ('色彩坐标', '四行定性描述——底色、强调、明暗、手法。不写具体色值：影片的色值随拷贝、修复版与放映设备变化，写死反而误导。'),
        ('三处看点', '可以直接去找的画面，按影片内的时间顺序排列，描述场景而不标时码。'),
        ('同调参考', '同一色彩思路的另外两部片子，只标片名、原文名、年份、导演与一句用途，不作展开。'),
        ('互见', '每页右上角标出本条在《色彩与影调》中的页码，可两册对读。'),
    ]
    for k, v in rows:
        pp = doc.add_paragraph()
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pp.paragraph_format.space_before = Pt(0)
        pp.paragraph_format.space_after = Pt(6)
        pp.paragraph_format.line_spacing = Pt(9.6 * 1.14 * 1.7)
        pp.paragraph_format.left_indent = Cm(2.6)
        pp.paragraph_format.first_line_indent = Cm(-2.6)
        set_font(pp.add_run(k + '　'), '思源宋体 CN', 9.2, True, WINE)
        set_font(pp.add_run(v), '思源宋体 CN', 9.6, False, INK)


def toc_section(doc, items, pm):
    p = para(doc, '目　录', size=17, bold=True, after=4, line=1.4)
    top_rule(p)
    para(doc, '总目只列组次与组内片目区间；逐条片名见各组扉页的「本组片目」，'
              '全部影片（含同调参考）见书末片名总索引。', size=8.8, color=GREY, after=6, line=1.5)
    for i, (g, a, b) in enumerate(GROUPS, 1):
        page = pm.get('g%02d' % i, '')
        sel = [it for it in items if a <= int(it['no']) <= b]
        pp = doc.add_paragraph()
        pp.paragraph_format.space_before = Pt(4)
        pp.paragraph_format.space_after = Pt(1)
        pp.paragraph_format.line_spacing = Pt(9.6 * 1.14 * 1.55)
        dots(pp, 9250)
        link(pp, 'g%02d' % i, [('%02d　%s' % (i, g), '思源宋体 CN', 9.8, True, INK)])
        set_font(pp.add_run('　　%03d–%03d　%d 条' % (a, b, b - a + 1)),
                 '思源宋体 CN', 8.4, False, LGREY)
        if sel:
            set_font(pp.add_run('　'), '思源宋体 CN', 8.4, False, LGREY)
            names = '、'.join('《%s》' % it['film']['cn'] for it in sel)
            set_font(pp.add_run(names), '思源宋体 CN', 8.2, False, GREY)
        if page:
            set_font(pp.add_run('\t' + str(page)), '思源宋体 CN', 9.4, True, GREY)
    p = para(doc, '', size=2, before=6, after=2)
    for nm, key in (('附录一　导演索引', 'apx1'), ('附录二　按年代检索', 'apx2'),
                    ('附录三　片名总索引', 'apx3'), ('参考文献', 'refs')):
        page = pm.get(key, '')
        pp = doc.add_paragraph()
        pp.paragraph_format.space_before = Pt(2)
        pp.paragraph_format.space_after = Pt(2)
        pp.paragraph_format.line_spacing = Pt(9.6 * 1.14 * 1.55)
        dots(pp, 9250)
        link(pp, key, [(nm, '思源宋体 CN', 9.8, True, INK)])
        if page:
            set_font(pp.add_run('\t' + str(page)), '思源宋体 CN', 9.4, True, GREY)


# ---------------------------------------------------------------- 附录

def appendix_director(doc, items):
    p = para(doc, '附录一　导演索引', size=16, bold=True, after=4, line=1.4)
    top_rule(p)
    para(doc, '按导演姓氏拼音排序。列出其在本册中出现的全部影片（主片加粗，参考片不加粗），'
              '括号内为影片年份与本册条目号。', size=9.2, color=GREY, after=8, line=1.6)
    idx = {}
    for it in items:
        f = it['film']
        for d in [x.strip() for x in f['dir'].replace('/', '、').split('、') if x.strip()]:
            e = idx.setdefault(d, {}).setdefault((f['cn'], f['year']), {'main': False, 'nos': set()})
            e['main'] = True
            e['nos'].add(it['no'])
        for r in it['ref']:
            for d in [x.strip() for x in r['dir'].replace('/', '、').split('、') if x.strip()]:
                e = idx.setdefault(d, {}).setdefault((r['cn'], r['year']), {'main': False, 'nos': set()})
                e['nos'].add(it['no'])
    from pypinyin import lazy_pinyin
    # 全名拼音排序，避免同首字时顺序混乱
    def py(s):
        return ''.join(lazy_pinyin(s)).replace('·', '')
    for d in sorted(idx, key=py):
        films = sorted(idx[d].items(), key=lambda kv: (not kv[1]['main'], kv[0][1], kv[0][0]))
        pp = doc.add_paragraph()
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pp.paragraph_format.space_before = Pt(0)
        pp.paragraph_format.space_after = Pt(4)
        pp.paragraph_format.line_spacing = Pt(8.8 * 1.14 * 1.6)
        pp.paragraph_format.left_indent = Cm(3.4)
        pp.paragraph_format.first_line_indent = Cm(-3.4)
        set_font(pp.add_run(d + '　'), '思源宋体 CN', 9.0, True, INK)
        for j, ((cn, y), e) in enumerate(films):
            if j:
                set_font(pp.add_run('；'), '思源宋体 CN', 8.6, False, GREY)
            set_font(pp.add_run('《%s》' % cn), '思源宋体 CN', 8.6, e['main'],
                     INK if e['main'] else GREY)
            tag = '%s%s%s' % (y, '，主 ' if e['main'] else '，', '·'.join(sorted(e['nos'])))
            set_font(pp.add_run('（%s）' % tag), '思源宋体 CN', 7.8, False, LGREY)


def appendix_year(doc, items):
    p = para(doc, '附录二　按年代检索', size=16, bold=True, after=4, line=1.4)
    top_rule(p)
    para(doc, '主片按公映年代归段。同一部片子在不同章节被反复引用，是色彩史的正常现象：'
              '一种做法成立之后，会被后来者反复借用。', size=9.2, color=GREY, after=8, line=1.6)
    bands = [('1950 年以前', 0, 1949), ('1950–1959', 1950, 1959), ('1960–1969', 1960, 1969),
             ('1970–1979', 1970, 1979), ('1980–1989', 1980, 1989), ('1990–1999', 1990, 1999),
             ('2000–2009', 2000, 2009), ('2010–2019', 2010, 2019), ('2020 年以后', 2020, 2100)]
    for name, a, b in bands:
        sel = [it for it in items if a <= int(it['film']['year']) <= b]
        if not sel:
            continue
        pp = doc.add_paragraph()
        pp.paragraph_format.space_before = Pt(6)
        pp.paragraph_format.space_after = Pt(3)
        set_font(pp.add_run(name + '　'), '思源宋体 CN', 10, True, WINE)
        set_font(pp.add_run('%d 部' % len(sel)), '思源宋体 CN', 8.4, False, LGREY)
        txt = '；'.join('《%s》（%s，%s，%s）' % (it['film']['cn'], it['film']['year'],
                                              it['film']['dir'], it['no']) for it in sel)
        pp = doc.add_paragraph()
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pp.paragraph_format.space_before = Pt(0)
        pp.paragraph_format.space_after = Pt(4)
        pp.paragraph_format.line_spacing = Pt(8.8 * 1.14 * 1.65)
        set_font(pp.add_run(txt), '思源宋体 CN', 8.6, False, GREY)


def appendix_title(doc, items):
    p = para(doc, '附录三　片名总索引', size=16, bold=True, after=4, line=1.4)
    top_rule(p)
    para(doc, '按中文片名拼音排序，主片与参考片合并。括号内为年份与所在条目号；'
              '标「主」者为本册展开介绍的影片。', size=9.2, color=GREY, after=8, line=1.6)
    from pypinyin import lazy_pinyin

    def py(s):
        return ''.join(lazy_pinyin(s)).replace('·', '')

    seen = {}
    for it in items:
        for cn, y, main in [(it['film']['cn'], it['film']['year'], True)] + \
                           [(r['cn'], r['year'], False) for r in it['ref']]:
            e = seen.setdefault((cn, y), [set(), False])
            e[0].add(it['no'])
            e[1] = e[1] or main
    keys = sorted(seen, key=lambda k: (0 if k[0][0].isascii() else 1, py(k[0]), k[1]))
    latin = [k for k in keys if k[0][0].isascii()]
    cjk = [k for k in keys if not k[0][0].isascii()]

    def one_line(ks, cols=2):
        # 用固定两列表格而非 tab：长条目换行时不串到对面栏
        step = (len(ks) + cols - 1) // cols
        tbl = doc.add_table(rows=step, cols=cols)
        no_borders(tbl)
        fixed(tbl, [Cm(15.9 / cols)] * cols)
        for i in range(step):
            for c in range(cols):
                j = i + c * step
                pp = tbl.cell(i, c).paragraphs[0]
                pp.paragraph_format.space_before = Pt(0)
                pp.paragraph_format.space_after = Pt(3)
                pp.paragraph_format.line_spacing = Pt(8.2 * 1.14 * 1.5)
                if j >= len(ks):
                    continue
                k = ks[j]
                nos, main = seen[k]
                set_font(pp.add_run('《%s》' % k[0]), '思源宋体 CN', 8.4,
                         main, INK if main else GREY)
                set_font(pp.add_run('（%s　%s%s）' % (k[1], '主·' if main else '', '/'.join(sorted(nos)))),
                         '思源宋体 CN', 7.4, False, LGREY)

    if latin:
        para(doc, '数字与字母开头', size=8.0, bold=True, color=WINE,
             before=2, after=3, align=WD_ALIGN_PARAGRAPH.LEFT, line=1.3)
        one_line(latin, cols=1)
    one_line(cjk, cols=2)
    para(doc, '', size=6, before=0, after=0, line=1.0)


def refs_section(doc):
    p = para(doc, '参考文献', size=16, bold=True, after=4, line=1.4)
    top_rule(p)
    items = [
        'Bordwell, David. 《电影艺术：形式与风格》. 北京：北京联合出版公司，2015.',
        'Bordwell, David. 《光影之中：电影摄影的技艺》. 2020.',
        'Storaro, Vittorio. 《色之光：斯托拉罗谈电影摄影》. 2019.',
        'Ballinger, Alexander & Mottram, Emily. 《阅读电影色彩》. 2018.',
        'Misek, Richard. Chromatic Cinema: A History of Screen Color. Wiley-Blackwell, 2010.',
        'Higgins, Scott. Harnessing the Technicolor Rainbow. University of Texas Press, 2007.',
        'Yumibe, Joshua. Moving Color: Early Film, Mass Culture, Modernism. Rutgers, 2012.',
        'Street, Sarah. Colour Films in Britain: The Negotiation of Innovation. BFI, 2012.',
        'Deakins, Roger. Team Deakins（播客与访谈集）. 2020–.',
        'American Cinematographer（期刊，历年摄影阐述与调色访谈）.',
        '《色彩与影调：128 组配色原理、影调与调色配方的逐条图释》. 本书编写组，2026.',
    ]
    for s in items:
        pp = doc.add_paragraph()
        pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pp.paragraph_format.space_before = Pt(0)
        pp.paragraph_format.space_after = Pt(5)
        pp.paragraph_format.line_spacing = Pt(8.8 * 1.14 * 1.6)
        pp.paragraph_format.left_indent = Cm(0.9)
        pp.paragraph_format.first_line_indent = Cm(-0.9)
        set_font(pp.add_run(s), '思源宋体 CN', 8.8, False, GREY)


# ---------------------------------------------------------------- 收尾

def full_bleed_cover(doc, path, w_cm=21.0, h_cm=29.7):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before, pf.space_after = Pt(0), Pt(0)
    pf.line_spacing = 1
    run = p.add_run()
    run.add_picture(path, width=Cm(w_cm), height=Cm(h_cm))
    drawing = run._element.find(qn('w:drawing'))
    inline = drawing.find(qn('wp:inline'))
    extent = inline.find(qn('wp:extent'))
    effect = inline.find(qn('wp:effectExtent'))
    docPr = inline.find(qn('wp:docPr'))
    graphic = inline.find(qn('a:graphic'))
    anchor = OxmlElement('wp:anchor')
    for k, v in (('distT', '0'), ('distB', '0'), ('distL', '0'), ('distR', '0'),
                 ('simplePos', '0'), ('relativeHeight', '1'), ('behindDoc', '1'),
                 ('locked', '0'), ('layoutInCell', '1'), ('allowOverlap', '1')):
        anchor.set(k, v)
    sp = OxmlElement('wp:simplePos')
    sp.set('x', '0')
    sp.set('y', '0')
    anchor.append(sp)
    for tag, rel in (('wp:positionH', 'page'), ('wp:positionV', 'page')):
        node = OxmlElement(tag)
        node.set('relativeFrom', rel)
        off = OxmlElement('wp:posOffset')
        off.text = '0'
        node.append(off)
        anchor.append(node)
    anchor.append(extent)
    if effect is not None:
        anchor.append(effect)
    anchor.append(OxmlElement('wp:wrapNone'))
    anchor.append(docPr)
    anchor.append(graphic)
    drawing.remove(inline)
    drawing.append(anchor)


def main():
    items = load_items()
    notes = load_notes()
    print('条目 %d' % len(items))
    by_no = {it['no']: it for it in items}

    pm = {}
    if os.path.exists(PAGEMAP):
        pm = json.load(open(PAGEMAP, encoding='utf-8')).get('index', {})
    sp = {}
    if os.path.exists(SRC_PAGEMAP):
        sp = json.load(open(SRC_PAGEMAP, encoding='utf-8')).get('index', {})

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(0)
    sec.left_margin = sec.right_margin = Cm(0)
    sec.header_distance = Cm(0)
    sec.footer_distance = Cm(0)
    sec.different_first_page_header_footer = True
    st = doc.styles['Normal']
    st.font.name = '思源宋体 CN'
    st.font.size = Pt(9)
    st.element.rPr.rFonts.set(qn('w:eastAsia'), '思源宋体 CN')

    cover = os.environ.get('BOOK_COVER') or os.path.join(BOOK, '03_图版', '封面_A4.jpg')
    if os.path.exists(cover):
        full_bleed_cover(doc, cover)
    else:
        print('缺封面', cover)

    run_txt = '影片片单 · 与《色彩与影调》128 条对照'
    body = doc.add_section(WD_SECTION.NEW_PAGE)
    body.page_width, body.page_height = Cm(21), Cm(29.7)
    body.top_margin, body.bottom_margin = Cm(1.9), Cm(1.8)
    body.left_margin, body.right_margin = Cm(2.0), Cm(2.0)
    body.different_first_page_header_footer = False
    body.header.is_linked_to_previous = False
    body.footer.is_linked_to_previous = False
    hp = body.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(hp.add_run(run_txt), '思源宋体 CN', 8, False, LGREY)
    fp = body.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = fp.add_run()
    fld = OxmlElement('w:fldSimple')
    fld.set(qn('w:instr'), 'PAGE')
    r._element.addnext(fld)
    set_font(r, '思源宋体 CN', 8, False, LGREY)

    title_page(doc)
    doc.add_page_break()
    copyright_page(doc)
    doc.add_page_break()
    daodu_section(doc)
    doc.add_page_break()
    bianli_section(doc)
    doc.add_page_break()
    toc_section(doc, items, pm)

    for i, (g, a, b) in enumerate(GROUPS, 1):
        sel = [it for it in items if a <= int(it['no']) <= b]
        if not sel:
            continue
        divider(doc, g, sel, notes.get(g, ''), i)
        doc.add_page_break()
        for j, it in enumerate(sel):
            entry(doc, it, sp.get(it['no'], 0), i, newpage=(j > 0))

    doc.add_page_break()
    appendix_director(doc, items)
    doc.add_page_break()
    appendix_year(doc, items)
    doc.add_page_break()
    appendix_title(doc, items)
    doc.add_page_break()
    refs_section(doc)

    doc.save(OUT)
    print('保存', OUT, os.path.getsize(OUT))


if __name__ == '__main__':
    main()
