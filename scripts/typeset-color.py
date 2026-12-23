# -*- coding: utf-8 -*-
"""色彩与影调：配色原理 128 条 —— A4 图册排版（单册）。

与第一册《画风图鉴》共用骨架（封面整页出血／编例／目录／组扉页／一条一页／
两遍页码闭环／书签），按本册结构做了五处改写：

  1. 一条一页改为「顶图横置 17 cm + 下方六色色条 + 双栏四段」，
     不再用左图右文的竖版 —— 本册图是横向 1.46:1，右栏塞不下 17 cm 的图。
  2. 年代轴（三节点六列）改义为「色卡三色 + 占比」，六色全列；色块用单元格底纹画，
     不叠在图上，保证图版逐像素干净。
  3. 新增「色彩图谱总表」替代总年表：按主色色相 12 档归段，跨组对照。
  4. 组扉页加「本组色带」——把该组各条主色排成一条连续色带，先看色域再看条目。
  5. 15 张对比示意图（010/081/082/085–096）仍走同一版式，只在图注标「对比示意」。

用法：
  python 排版_色彩.py
输出：色彩与影调\\画册_色彩与影调.docx
"""
import glob, importlib.util, io, json, os, re

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
BOOK = os.environ.get('CTA_BOOK') or os.path.join(
    os.path.dirname(HERE), 'books', 'color')
DATA = os.path.join(BOOK, '00_数据')
IMG = os.path.join(BOOK, '03_图版', '书的图')
OUT = os.path.join(BOOK, '画册_色彩与影调.docx')
PAGEMAP = os.path.join(DATA, '页码.json')

WINE = RGBColor(0x6D, 0x28, 0x2A)
INK = RGBColor(0x1E, 0x1E, 0x1E)
GREY = RGBColor(0x55, 0x55, 0x55)
LGREY = RGBColor(0x8A, 0x8A, 0x8A)
RULE = 'C6B4B4'

TITLE = '色彩与影调'
SUBTITLE = '128 组配色原理、影调与调色配方的逐条图释'

# 一组：组名、起止序号 —— 与 00_数据\\条目.tsv 的「小组」列一致
GROUPS = [
    ('配色结构', 1, 12), ('影调', 13, 20), ('色温与白平衡', 21, 28),
    ('电影调色', 29, 44), ('经典配色', 45, 58), ('季节与时间色', 59, 66),
    ('色彩心理', 67, 76), ('特殊色彩处理', 77, 84), ('色彩理论', 85, 96),
    ('地域色彩', 97, 104), ('年代色彩', 105, 112), ('配色比例与模板', 113, 120),
    ('肤色与还原', 121, 128),
]

# 对比示意图：整幅为矢量绘制的对比图，不是摄影底图
CHARTS = {'010', '081', '082'} | {'%03d' % i for i in range(85, 97)}

FIELDS = ('no grp cn en '
          'c1 p1 c2 p2 c3 p3 c4 p4 c5 p5 c6 p6 '
          'origin craft story history prompt base carrier see').split()


# ---------------------------------------------------------------- 读取数据

def read_tsv(path):
    rows = []
    with io.open(path, encoding='utf-8') as f:
        for line in f:
            line = line.rstrip('\n')
            if line.strip():
                rows.append(line.split('\t'))
    return rows


def load_items():
    rows = []
    for a in read_tsv(os.path.join(DATA, '条目.tsv')):
        rows.append(dict(no=a[0], grp=a[2].replace(' ', ''), cn=a[3], en=a[4]))
    return rows


def load_texts():
    texts = {}
    for p in sorted(glob.glob(os.path.join(DATA, '释文_*.tsv'))):
        for a in read_tsv(p):
            if len(a) < 24:
                print('字段不足，跳过', a[0], len(a))
                continue
            texts[a[0]] = dict(zip(FIELDS, a))
    return texts


def load_notes():
    """组导言：_释文\\组导言.py 的 NOTES[组名]。"""
    p = os.path.join(os.path.dirname(HERE), '_释文', '组导言.py')
    if not os.path.exists(p):
        return {}
    spec = importlib.util.spec_from_file_location('gy', p)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return {k.replace(' ', ''): v for k, v in m.NOTES.items()}


def imgpath(no):
    p = os.path.join(IMG, '%s.jpg' % no)
    return p if os.path.exists(p) else None


# ---------------------------------------------------------------- 色彩工具

def hex2rgb(h):
    h = h.strip().lstrip('#')
    if len(h) != 6:
        return (128, 128, 128)
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def rgb2hsl(rgb):
    r, g, b = [v / 255.0 for v in rgb]
    mx, mn = max(r, g, b), min(r, g, b)
    l = (mx + mn) / 2
    if mx == mn:
        return 0.0, 0.0, l
    d = mx - mn
    s = d / (2 - mx - mn) if l > 0.5 else d / (mx + mn)
    if mx == r:
        h = ((g - b) / d) % 6
    elif mx == g:
        h = (b - r) / d + 2
    else:
        h = (r - g) / d + 4
    return h * 60, s, l


def txt_on(hexcolor):
    """色块上若压字，按相对亮度选深/浅。本册色块不压字，保留备用。"""
    r, g, b = [v / 255.0 for v in hex2rgb(hexcolor)]
    return INK if (0.299 * r + 0.587 * g + 0.114 * b) > 0.62 else RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------- docx 基件

def set_font(run, name='思源宋体 CN', size=9, bold=False, color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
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
    # 表格左缩进显式归零：LibreOffice 对缺省 tblInd 的表按旧式 0.19cm 处理，
    # 会让六列数值表整体左移约 7pt，与上方色条左端错开。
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


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hexcolor.strip().lstrip('#').upper())
    tcPr.append(shd)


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
    el.set(qn('w:space'), '6')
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


def _run(text, font='思源宋体 CN', size=9, bold=False, color=INK):
    r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts')
    rf.set(qn('w:ascii'), font)
    rf.set(qn('w:hAnsi'), font)
    rf.set(qn('w:eastAsia'), font)
    rPr.append(rf)
    if bold:
        rPr.append(OxmlElement('w:b'))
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


def elink(p, url, runs):
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    hl = OxmlElement('w:hyperlink')
    rid = p.part.relate_to(url, RT.HYPERLINK, is_external=True)
    hl.set(qn('r:id'), rid)
    hl.set(qn('w:history'), '1')
    for item in runs:
        hl.append(_run(*item))
    p._p.append(hl)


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
    mrPr = pPr.find(qn('w:rPr'))
    if mrPr is not None:
        pPr.remove(mrPr)
    mrPr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts')
    for a in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rf.set(qn(a), '思源宋体 CN')
    mrPr.append(rf)
    pPr.append(mrPr)


def para(doc, text='', name='思源宋体 CN', size=10, bold=False, color=INK,
         align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=4, line=1.5, indent=0.0):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = Pt(size * 1.14 * line)
    if indent:
        p.paragraph_format.first_line_indent = Cm(indent)
    if text:
        set_font(p.add_run(text), name, size, bold, color)
    return p


# ---------------------------------------------------------------- 条目页

def swatch_band(doc, tx):
    """六色色条 + 数值：整幅位图（色条.py 预生成，色块与 HEX 同一张图）。

    早先用表格底纹画色块，首列被单元格边距挤出宽度；改用「位图色块 + 独立
    数值表」后，表格在 LibreOffice 里按页面居中，整体左移约 7 pt，与色块错开。
    现在数值也画进位图，页面只剩一次插图，两段天然对齐。
    """
    png = os.path.join(BOOK, '03_图版', '色条', tx['no'] + '.png')
    if os.path.exists(png):
        ps = doc.add_paragraph()
        ps.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ps.paragraph_format.space_before = Pt(5)
        ps.paragraph_format.space_after = Pt(1)
        ps.paragraph_format.keep_with_next = True
        ps.add_run().add_picture(png, width=Cm(17.0), height=Cm(17.0 * 188 / 2004))
    return None


def hsl_line(doc, tx):
    """主色（占比最大者）的 HSL 三值与占比，供读者按数值复算。"""
    best, bestp, bests = tx['c1'], -1.0, tx['p1']
    for k in range(1, 7):
        p = tx['p%d' % k].replace('%', '').strip()
        try:
            v = float(p)
        except ValueError:
            v = 0.0
        if v > bestp:
            bestp, best, bests = v, tx['c%d' % k], tx['p%d' % k]
    h, s, l = rgb2hsl(hex2rgb(best))
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = Pt(10)
    set_font(p.add_run('主色　'), '思源黑体 CN', 7.6, True, WINE)
    set_font(p.add_run('%s　' % best.upper()), 'Noto Serif', 7.6, False, INK)
    set_font(p.add_run('色相 %d°　明度 %d%%　纯度 %d%%　占 %s'
                       % (round(h), round(l * 100), round(s * 100), bests)),
             '思源宋体 CN', 7.6, False, GREY)
    return p


SEC_LABEL = (('origin', '定义'), ('craft', '构成'), ('story', '用例'), ('history', '边界'))


def entry(doc, it, tx, first=False):
    """一条一页：标题／横置大图／图注／六色条／HSL／双栏四段／配方／参见。"""
    ph = doc.add_paragraph()
    ph.paragraph_format.space_before = Pt(0 if first else 0)
    ph.paragraph_format.space_after = Pt(3)
    ph.paragraph_format.keep_with_next = True
    ph.paragraph_format.line_spacing = Pt(17)
    if not first:
        ph.paragraph_format.page_break_before = True
    set_font(ph.add_run(it['no'] + '　'), '思源宋体 CN', 8.5, False, LGREY)
    set_font(ph.add_run(it['cn']), '思源黑体 CN', 13, True, WINE)
    set_font(ph.add_run('　' + it['en']), '霞鹜文楷 CN', 8, False, GREY)
    bookmark(ph, 'e' + it['no'])

    src = imgpath(it['no'])
    if src:
        pi = doc.add_paragraph()
        pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pi.paragraph_format.space_before = Pt(1)
        pi.paragraph_format.space_after = Pt(2)
        pi.paragraph_format.keep_with_next = True
        pi.add_run().add_picture(src, width=Cm(17.0))

    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cap.paragraph_format.space_before = Pt(0)
    cap.paragraph_format.space_after = Pt(4)
    cap.paragraph_format.keep_with_next = True
    set_font(cap.add_run('图　'), '思源黑体 CN', 7, True, WINE)
    if it['no'] in CHARTS:
        capt = '对比示意（矢量绘制，非出图） · 1216×832 → 1024×700 书图位'
    else:
        capt = '底图经确定性调色 · %s · 1216×832 出图 → 1024×700 书图位 · 24 步' % tx['base']
    set_font(cap.add_run(capt), '思源宋体 CN', 6.6, False, LGREY)

    swatch_band(doc, tx)
    hsl_line(doc, tx)

    # 双栏四段：左栏 定义／构成，右栏 用例／边界
    tb = doc.add_table(rows=1, cols=2)
    tb.alignment = WD_TABLE_ALIGNMENT.CENTER
    no_borders(tb)
    fixed(tb, [Cm(8.5), Cm(8.5)], cellmar_right=0.0, cellmar_left=0.0)
    row_height(tb.rows[0], 1.0, 'atLeast')
    for col, keys in ((0, ('origin', 'craft')), (1, ('story', 'history'))):
        cell = tb.cell(0, col)
        cell.paragraphs[0]._p.getparent().remove(cell.paragraphs[0]._p)
        for k, key in enumerate(keys):
            label = dict(SEC_LABEL)[key]
            p = cell.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_before = Pt(0 if k == 0 else 8)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = Pt(10.4 * 1.14 * 1.50)
            p.paragraph_format.right_indent = Cm(0.34 if col == 0 else 0.0)
            p.paragraph_format.left_indent = Cm(0.34 if col == 1 else 0.0)
            set_font(p.add_run(label + '　'), '思源黑体 CN', 8.6, True, WINE)
            set_font(p.add_run(tx[key]), '思源宋体 CN', 10.4, False, INK)

    pp = doc.add_paragraph()
    pp.paragraph_format.space_before = Pt(8)
    pp.paragraph_format.space_after = Pt(1)
    pp.paragraph_format.line_spacing = Pt(11.2)
    set_font(pp.add_run('复现配方　'), '思源黑体 CN', 8.2, True, WINE)
    # 此处不再重复尺寸与载体（图注已给），只交代可复现的性质：六色是成图实测而非设计指定。
    set_font(pp.add_run('（确定性调色，无生成式改色；六色为成图实测占比，非设计指定）'),
             '思源宋体 CN', 6.8, False, GREY)
    pq = doc.add_paragraph()
    pq.paragraph_format.space_before = Pt(1)
    pq.paragraph_format.space_after = Pt(0)
    pq.paragraph_format.line_spacing = Pt(7.8 * 1.14 * 1.14)
    pq.paragraph_format.left_indent = Cm(0.62)
    pq.paragraph_format.first_line_indent = Cm(-0.62)
    set_font(pq.add_run('›　'), 'Noto Serif', 7.6, False, LGREY)
    set_font(pq.add_run(tx['prompt']), 'Noto Serif', 7.6, False, RGBColor(0x33, 0x33, 0x33))

    ps = doc.add_paragraph()
    ps.paragraph_format.space_before = Pt(5)
    ps.paragraph_format.space_after = Pt(0)
    ps.paragraph_format.line_spacing = Pt(10.4)
    set_font(ps.add_run('参见　'), '思源黑体 CN', 7.4, True, GREY)
    set_font(ps.add_run(tx['see']), '思源宋体 CN', 7.4, False, GREY)


# ---------------------------------------------------------------- 组扉页

def divider(doc, gname, items, note, bname=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(26)
    p.paragraph_format.page_break_before = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.add_run(gname), '思源黑体 CN', 26, True, WINE)
    if bname:
        bookmark(p, bname)
    span = '%s — %s' % (items[0]['no'], items[-1]['no'])
    para(doc, '第 %s 条　共 %d 条' % (span, len(items)),
         '霞鹜文楷 CN', 11, False, GREY, WD_ALIGN_PARAGRAPH.CENTER, before=6, after=10)

    if note:
        pn = doc.add_paragraph()
        pn.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pn.paragraph_format.left_indent = Cm(1.4)
        pn.paragraph_format.right_indent = Cm(1.4)
        pn.paragraph_format.line_spacing = Pt(9.6 * 1.14 * 1.5)
        set_font(pn.add_run(note), '思源宋体 CN', 9.6, False, GREY)

    # 本组色带：各条主色连续排列，先看色域再翻条目
    band = doc.add_table(rows=1, cols=len(items))
    band.alignment = WD_TABLE_ALIGNMENT.CENTER
    no_borders(band)
    fixed(band, [Cm(17.0 / len(items))] * len(items), cellmar_right=0, cellmar_left=0)
    row_height(band.rows[0], 0.62, 'exact')
    for k, it in enumerate(items):
        c = band.cell(0, k)
        shade(c, it['hex'])
        pc = c.paragraphs[0]
        pc.paragraph_format.space_before = Pt(0)
        pc.paragraph_format.space_after = Pt(0)
        pc.paragraph_format.line_spacing = Pt(1)
        set_font(pc.add_run(''), '思源宋体 CN', 1, False, INK)
    pb = doc.add_paragraph()
    pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pb.paragraph_format.space_before = Pt(2)
    pb.paragraph_format.space_after = Pt(6)
    set_font(pb.add_run('本组色带　各条主色依序排列 · %d 段' % len(items)),
             '思源宋体 CN', 6.6, False, LGREY)

    ncol = 3 if len(items) <= 12 else (4 if len(items) <= 24 else 5)
    ph = doc.add_paragraph()
    ph.paragraph_format.space_before = Pt(8)
    ph.paragraph_format.space_after = Pt(2)
    set_font(ph.add_run('本组条目'), '思源黑体 CN', 9, True, WINE)
    nt = doc.add_table(rows=0, cols=ncol)
    nt.alignment = WD_TABLE_ALIGNMENT.CENTER
    nt.autofit = False
    nr = (len(items) + ncol - 1) // ncol
    for r in range(nr):
        row = nt.add_row()
        for c in range(ncol):
            k = c * nr + r
            cell = row.cells[c]
            cell.width = Cm(16.4 / ncol)
            pc = cell.paragraphs[0]
            pc.paragraph_format.space_after = Pt(1)
            pc.paragraph_format.line_spacing = Pt(8.4 * 1.14)
            if k < len(items):
                it = items[k]
                link(pc, 'e' + it['no'],
                     [(it['no'] + ' ', '思源宋体 CN', 7.2, False, LGREY),
                      (it['cn'], '思源宋体 CN', 8.4, False, INK)])

    i0 = items[0]
    wp = imgpath(i0['no'])
    if os.path.exists(wp):
        pi = doc.add_paragraph()
        pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pi.paragraph_format.space_before = Pt(10)
        pi.add_run().add_picture(wp, width=Cm(9.6))
        pc = doc.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pc.paragraph_format.space_before = Pt(2)
        set_font(pc.add_run('图版样张　%s　%s' % (i0['no'], i0['cn'])),
                 '霞鹜文楷 CN', 8, False, GREY)


# ---------------------------------------------------------------- 前置页

def copyright_page(doc):
    for _ in range(2):
        para(doc, '', after=0)
    para(doc, '版本与版权', '思源黑体 CN', 16, True, WINE, WD_ALIGN_PARAGRAPH.CENTER, after=4)
    para(doc, 'Version and Rights', '思源宋体 CN', 8.5, False, GREY, WD_ALIGN_PARAGRAPH.CENTER, after=20)
    para(doc, '色彩与影调：128 组配色原理、影调与调色配方的逐条图释', '思源宋体 CN', 10.5, True, INK,
         WD_ALIGN_PARAGRAPH.CENTER, after=2)
    para(doc, '／本书编写组　编', '思源宋体 CN', 9.5, False, INK, WD_ALIGN_PARAGRAPH.CENTER, after=22)

    rows = [
        ('版　　本', 'v1.0　2026 年 12 月 23 日'),
        ('开　　本', '210 mm × 297 mm（A4，十六开）'),
        ('篇　　幅', '十三组 · 128 条 · 图版 128 幅（含对比示意 15 幅）· 正文约 64 千字'),
        ('发布文件', 'PDF（A4 定版）／EPUB 3（流式）／docx（排版源档）'),
        ('内容许可', 'CC BY-NC-SA 4.0（署名—非商业性使用—相同方式共享）'),
        ('代码许可', 'MIT（调色引擎、排版与校验脚本）'),
        ('图版性质', 'AI 生成底图 ＋ 确定性调色；对比示意为矢量绘制'),
        ('引用格式', '本书编写组：《色彩与影调》v1.0，2026 年，第 __ 条。'),
        ('勘误渠道', '项目仓库 Issues：注明序号、问题类型与证据'),
    ]
    for k, v in rows:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Cm(2.2)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = Pt(9 * 1.14 * 1.4)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(3.4), WD_TAB_ALIGNMENT.LEFT)
        set_font(p.add_run(k), '思源黑体 CN', 9, False, INK)
        set_font(p.add_run('\t' + v), '思源宋体 CN', 9, False, INK)

    para(doc, '', after=8)
    para(doc, '权利说明', '思源黑体 CN', 9, True, INK, WD_ALIGN_PARAGRAPH.LEFT, after=3)
    para(doc, '本册的文字、条目编排、色卡、色彩图谱、术语表、索引、配方与封面设计，由本书编写组撰写与整理，'
              '按 CC BY-NC-SA 4.0 授权：可自由复制、转载、改编用于教学与研究，须署名、注明版本与出处、'
              '标明是否修改，并以相同许可共享；不得用于商业转售或付费课程。调色引擎与排版脚本按 MIT 授权，'
              '可自行取用、改写与再分发。书中提及的品牌名、影片名与商标，权利归各自权利人，此处仅作说明与评论之用。',
         '思源宋体 CN', 8.6, False, INK, WD_ALIGN_PARAGRAPH.JUSTIFY, after=6, line=1.5, indent=0.6)
    para(doc, '使用限度', '思源黑体 CN', 9, True, INK, WD_ALIGN_PARAGRAPH.LEFT, after=3)
    para(doc, '色值以 sRGB 记录，屏幕所见随显示设备与色彩管理而异；需要精确比对时以随书色卡的十六进制值为准，'
              '不以纸面印象为准。配方描述的是可复现的色彩关系，不指认任何特定影片、广告或作品的调色参数。',
         '思源宋体 CN', 8.6, False, INK, WD_ALIGN_PARAGRAPH.JUSTIFY, after=14, line=1.5, indent=0.6)
    para(doc, '本册为开源学习资料，欢迎勘误、改编与再分发。', '思源宋体 CN', 9, True, INK,
         WD_ALIGN_PARAGRAPH.CENTER, after=0)
    doc.add_page_break()


def ai_page(doc):
    """生成与处理声明：本册与其他册最大的不同是「不靠生成改色」。"""
    for _ in range(2):
        para(doc, '', after=0)
    para(doc, '生成与处理声明', '思源黑体 CN', 16, True, WINE, WD_ALIGN_PARAGRAPH.CENTER, after=16)
    body = [
        '一、底图的生成。本册全部图版共用两张底图：一张为天台人像（黄昏暖光，人物居中偏右），'
        '一张为五色竖条纹色板。两者均由本地部署的生成式模型产出，统一 24 步采样、1216×832 像素，'
        '未使用任何在世艺术家的作品图作为参考图，未做图生图迁移。底图只提供构图、光影与材质，颜色不是它的重点。',
        '二、色彩的处理。每一条的颜色变换，由本书自研的确定性调色引擎按配方逐条施加：引擎以底图为唯一输入，'
        '串接白平衡、色相偏移、色彩混合、CDL、对比与曲线、伽马、饱和度与选择性饱和度、调色板映射、渐变映射、'
        '双色调、色调分离、量化、泛光、提亮与压暗、模糊、暗角、颗粒、分离色调等二十余类算子，'
        '参数写在配方里。运算逐像素进行，种子固定，同一底图与同一配方必得同一结果，可完全复现。',
        '三、构图不变。所有条目与底图逐像素对齐：形体的位置、边缘、明暗结构一律不动，改变的只有颜色。'
        '本册未使用生成式模型对任一图版做重绘、扩图、局部替换或手工修补，也不存在「用 AI 改色」这一步。'
        '这一点可由随书脚本核验：把任一条目的配方重新跑一遍，应得同一张图。',
        '四、色卡的取法。每条的六色由 k-means 在图上取峰（k=5–7，按面积排序），再换算为 sRGB 十六进制与面积占比。'
        '占比是该色在画面中占据的面积比，不是主观配比；色条按占比降序排列，第一格即主色。',
        '五、对比示意。010、081、082 与 085–096 共十五幅不是摄影图版，而是矢量绘制的对比图：'
        '灰阶阶数对比、量化级数对比、色相环与色相关系。它们由代码直接绘制，不经过模型，也不含摄影内容，'
        '图注标「对比示意（矢量绘制）」以示区别。',
        '六、性质与限度。图版呈现的是配方效果，用于教学辨认与配方写作参考；它不复制任何具体影片、广告或作品的画面，'
        '也不表示所绘人物与场景真实存在。色值为 sRGB 记录，屏幕所见受显示设备与色彩管理影响；'
        '需要精确比对时以十六进制值为准。凡模型底图本身带来的偏差（如条纹色板的边缘、人像的发丝），'
        '已在图注与口径说明中标明，不作为色彩判据。',
    ]
    for t in body:
        para(doc, t, '思源宋体 CN', 9.5, False, INK, WD_ALIGN_PARAGRAPH.JUSTIFY, after=8, line=1.65, indent=0.74)
    doc.add_page_break()


BIANLI = [
    '一、本册收配色、影调与调色类条目 128 条，按原理相近者分为十三组：配色结构十二、影调八、色温与白平衡八、'
    '电影调色十六、经典配色十四、季节与时间色八、色彩心理十、特殊色彩处理八、色彩理论十二、地域色彩八、'
    '年代色彩八、配色比例与模板八、肤色与还原八。条目序号连续编排，跨组引用即以序号指称。',

    '二、一条一页，不跨页。页面自上而下为：序号与名、横置大图、图注、六色色条、主色数值、双栏释文、复现配方、参见。'
    '图版固定铺 170 mm 宽（与版心同宽），六色色条与双栏文字共用同一宽度基准，翻页时左边界与右边界始终对齐。',

    '三、释文四段，标签固定为「定义」「构成」「用例」「边界」：定义交代条目是什么、出自哪套体系；'
    '构成写色相、明度、纯度之间的关系与具体数值做法；用例指典型画面、行业与场景，说明如何一眼认出；'
    '边界写它何时失效、常见误用与容易混淆的邻近概念。四段合起来约四百五十字，只写可核内容，'
    '数值给区间而不给「最佳值」，有争议处标「一说」。',

    '四、色卡六色，取自该条的成图，按面积降序排列。每格上方为色块、下方为十六进制与占比；'
    '色块只作色相与明度的直观对照，不作印刷比对——纸面受油墨与纸张影响，精确比对请用十六进制值。'
    '主色数值行给出该主色的色相角、明度、纯度与该色占比，便于按 HSL 复算或改写。',

    '五、复现配方为英文短语串，与调色引擎的算子链一一对应：先定白平衡与色相，再定对比与曲线，'
    '再定饱和度与调色板，最后定光效（泛光、暗角、颗粒）。配方不含随机项，同一条目重复生成结果一致。',

    '六、底图两类：人像底图（天台、黄昏暖光）与多色条纹底图（五色竖条）。凡涉及配色比例、'
    '色彩理论、色卡结构的条目用条纹底图，颜色关系清楚；凡涉及肤色、光线、场景气氛的条目用人像底图。'
    '图注标明所用底图，读者可据此判断哪些效果来自配方、哪些来自底图本身。',

    '七、十五幅对比示意为矢量绘制，用于说明阶数、量化与色相环关系（010 灰阶、081 量化级数、082 灰阶与色数、'
    '085–096 色彩理论）。这些条目不依赖摄影底图，图注标「对比示意」并单列说明，不与摄影图版混计。',

    '八、目录之后为「色彩图谱」：取全书 128 条的主色，按色相角十二档归段（另设近黑、近白与无彩色三段），'
    '段内按序号排列，可据此从「我要一个偏青的灰」直接找到对应条目。',

    '九、书末附术语表三十条（色相、彩度、明度、色温、色域、ΔE、分离色调、LUT 等），'
    '按概念从基础到应用排列，不按拼音；每条一句到三句，只解释本册用到的含义，不作百科式展开。',

    '十、索引三套：色值索引按十六进制的红、绿、蓝分量排序，可由一个色值反查条目；'
    '条目索引按序号；西文索引按英文名。三套索引均可点击跳转，PDF 另附两级书签大纲（组、条目）。',

    '十一、页码经两遍闭环：先排一遍、导出 PDF 取得实际页码，回写后重排、再导出，并挂书签与文档元数据。'
    '目录、组扉页条目表与三套索引的页码均取第二遍结果。',

    '十二、本册以开源学习资料形式发布：文字与编排按 CC BY-NC-SA 4.0 授权，调色引擎与排版脚本按 MIT 授权；'
    '128 条配方、底图分工、算子顺序与色卡数据随书公开，可逐条复现、改写与二次开发。'
    '图版一律标「AI 生成底图 · 确定性调色」，不以生成图冒充原作。',
]


def bianli_section(doc):
    p = para(doc, '编　例', '思源黑体 CN', 18, True, WINE, WD_ALIGN_PARAGRAPH.CENTER, after=14)
    bookmark(p, 'bianli')
    for t in BIANLI:
        para(doc, t, '思源宋体 CN', 9.5, False, INK, WD_ALIGN_PARAGRAPH.JUSTIFY, after=5, line=1.42, indent=0.74)
    doc.add_page_break()


DAODU = [
    '这本册子只讲一件事：颜色是怎么被组织起来的。它不介绍某位调色师，也不复述某部影片的色调，'
    '而是把「配色结构、影调、色温、调色、心理、地域、年代、比例、肤色」拆成 128 个可以单独指认的关系，'
    '每一条给一张图、一张色卡、四段文字与一串可复现的配方。读法有四种，按需要挑一种即可。',

    '一、按色相查。翻到书末的「色彩图谱」，全书 128 条的主色被归到十二个色相档里：想要偏橙的暖调，'
    '看 30°–60° 一档；想要偏青的冷调，看 180°–210° 一档；想要说不出颜色的灰，看近黑、近白与无彩色三段。'
    '每档后面列着条目号与名称，读到哪一条，顺着序号翻回去即可。查色时先定色相、再定明度、最后看纯度，'
    '三步之内基本能落到某一条上。',

    '二、按用途查。十三组本身就是按用途分的：做界面与品牌系统看「配色结构」，拍人像看「肤色与还原」，'
    '做影片与短剧看「电影调色」与「影调」，做海报与包装看「经典配色」与「配色比例与模板」，'
    '做季节与节庆内容看「季节与时间色」。每组扉页有一段导言、一张本组色带与全部条目，先扫色带再挑条目，'
    '比逐页翻快得多。',

    '三、按色卡取色。每页的六色色条下方都有十六进制值与占比，书末的色值索引把这些色值按红、绿、蓝分量排好。'
    '手上有一个色值、想知道它属于哪种关系，就去索引里找最近的几条，看它们的配方怎样组织同族色——'
    '这比凭感觉调色可靠。需要落到工程里时，直接取六色做调色板，占比就是建议面积。',

    '四、按配方复现。每页末尾的英文配方是完整算子链的摘要，写法与调色引擎一致：先前段（白平衡、色相、混合），'
    '再中段（对比、曲线、伽马、饱和度），再后段（调色板、渐变、双色调），最后光效（泛光、暗角、颗粒）。'
    '把配方抄进自己的流程，或按它的顺序重写一遍，得到的关系与书里一致；换个底图，关系仍在，颜色会随底图走，'
    '这正是配方与滤镜的区别。',

    '五、图的限度。本册所有图版共用两张底图，颜色是唯一变量：构图、人物、光影结构都不动。'
    '所以看图时请看颜色，不要看内容——图里那个人是谁、那面墙是什么材质，都不是本条要说的。'
    '也正因如此，图中不会出现「换一个场景颜色还成不成立」的证据，那要靠读者自己拿配方去试。',

    '六、文的限度。释文写的是通行说法与可复现的做法，不写「最佳配色」这类结论：同一个互补关系，'
    '在广告里要压低纯度，在漫画里要拉满，两者都对，取决于载体与观看距离。凡涉及具体数值，给的是区间与档位；'
    '凡涉及来源，能指到体系（伊顿、孟塞尔、NCS、孟塞尔色立体、电影调色的通行做法）就指，指不到就标「一说」。'
    '读者若发现某条与自己的经验不合，多半是载体不同，不是条文错了——但也欢迎按勘误渠道提出。',
]


def daodu_section(doc):
    p = para(doc, '导　读', '思源黑体 CN', 18, True, WINE, WD_ALIGN_PARAGRAPH.CENTER, after=4)
    bookmark(p, 'guide')
    para(doc, '四种读法　图与文的限度', '思源宋体 CN', 8.5, False, GREY, WD_ALIGN_PARAGRAPH.CENTER, after=14)
    for t in DAODU:
        para(doc, t, '思源宋体 CN', 9.6, False, INK, WD_ALIGN_PARAGRAPH.JUSTIFY, after=8, line=1.62, indent=0.74)
    doc.add_page_break()


# ---------------------------------------------------------------- 目录

def toc_section(doc, pm, imap):
    para(doc, '目　录', '思源黑体 CN', 18, True, WINE, WD_ALIGN_PARAGRAPH.CENTER, after=6)
    para(doc, '组名与页码均可点击跳转', '思源宋体 CN', 8.5, False, GREY, WD_ALIGN_PARAGRAPH.CENTER, after=12)

    def trow(label, anchor, extra=''):
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(5)
        tp.paragraph_format.space_after = Pt(5)
        tp.paragraph_format.line_spacing = Pt(10.5 * 1.14 * 1.2)
        dots(tp)
        runs = [(label, '思源黑体 CN', 10.5, False, INK)]
        if extra:
            runs.append((extra, '思源宋体 CN', 9, False, GREY))
        runs.append((None, '思源宋体 CN', 9))
        runs.append((str(imap.get(anchor, '—')), '思源宋体 CN', 10.5, True, INK))
        link(tp, anchor, runs)

    trow('导读（怎样用这本书）', 'guide')
    trow('编例', 'bianli')
    for gi, (gname, lo, hi) in enumerate(GROUPS, 1):
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(5)
        tp.paragraph_format.space_after = Pt(5)
        tp.paragraph_format.line_spacing = Pt(10.5 * 1.14 * 1.2)
        dots(tp)
        link(tp, 'g%02d' % gi,
             [(gname, '思源黑体 CN', 10.5, False, INK),
              ('　%03d–%03d　%d 条' % (lo, hi, hi - lo + 1), '思源宋体 CN', 9, False, GREY),
              (None, '思源宋体 CN', 9),
              (str(pm.get(gname, '—')), '思源宋体 CN', 10.5, True, INK)])
    for label, anchor in (('色彩图谱（按色相归档）', 'spectrum'),
                          ('术语表（三十二条）', 'terms'),
                          ('色值索引（按十六进制）', 'idx0'),
                          ('条目索引（按序号）', 'idx1'),
                          ('西文索引（按英文名）', 'idx2'),
                          ('参考文献与检索入口', 'refs')):
        trow(label, anchor)
    para(doc, '', after=18)
    para(doc, '注：页码为各组扉页、图谱、术语、索引与参考文献首页所在页；条目索引与色值索引逐条给页码。',
         '思源宋体 CN', 8.5, False, GREY, WD_ALIGN_PARAGRAPH.CENTER, after=0, line=1.2)
    doc.add_page_break()


# ---------------------------------------------------------------- 色彩图谱

BANDS = [
    ('红　0°–30°', 0, 30), ('橙　30°–60°', 30, 60), ('黄　60°–90°', 60, 90),
    ('黄绿　90°–150°', 90, 150), ('青绿　150°–180°', 150, 180), ('青　180°–210°', 180, 210),
    ('蓝　210°–240°', 210, 240), ('蓝紫　240°–270°', 240, 270), ('紫　270°–300°', 270, 300),
    ('品红　300°–330°', 300, 330), ('玫红　330°–360°', 330, 360),
]


def band_of(hexcolor):
    h, s, l = rgb2hsl(hex2rgb(hexcolor))
    if l < 0.12:
        return '近黑（明度 < 12%）'
    if l > 0.90:
        return '近白（明度 > 90%）'
    if s < 0.12:
        return '无彩色（纯度 < 12%）'
    for name, lo, hi in BANDS:
        if lo <= h < hi:
            return name
    return '玫红　330°–360°'


def spectrum_section(doc, items, texts):
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.add_run('色　彩　图　谱'), '思源黑体 CN', 22, True, WINE)
    bookmark(p, 'spectrum')
    para(doc, '取全书 128 条主色，按色相角归段　段内按序号排列　可由「想要什么色」反查条目',
         '思源宋体 CN', 8.5, False, GREY, WD_ALIGN_PARAGRAPH.CENTER, before=2, after=10)
    para(doc, '主色指六色中占比最大的一格。色相角取 HSL 定义，先判明度（低于 12% 归近黑、高于 90% 归近白），'
              '再判纯度（低于 12% 归无彩色），其余按色相归档。同一档内的条目并不因此相似——'
              '红档里既有单色的红，也有互补关系里的红，读时以条目释文为准。',
         '思源宋体 CN', 8.6, False, GREY, WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=8, line=1.5, indent=0.6)

    order = [b[0] for b in BANDS] + ['近白（明度 > 90%）', '无彩色（纯度 < 12%）', '近黑（明度 < 12%）']
    bucket = {k: [] for k in order}
    for it in items:
        bucket[band_of(it['hex'])].append(it)

    for name in order:
        rows = bucket[name]
        if not rows:
            continue
        hp = doc.add_paragraph()
        hp.paragraph_format.space_before = Pt(11)
        hp.paragraph_format.space_after = Pt(3)
        hp.paragraph_format.keep_with_next = True
        top_rule(hp)
        # 档名左侧给一块该档的代表色
        rep = rows[0]['hex']
        set_font(hp.add_run('　'), '思源宋体 CN', 9, False, INK)
        r = hp.add_run()
        set_font(r, '思源宋体 CN', 9, False, INK)
        rPr = r._r.get_or_add_rPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), rep.strip().lstrip('#').upper())
        rPr.append(shd)
        r.add_text('　　　')
        set_font(hp.add_run(name), '思源黑体 CN', 9.5, True, WINE)
        set_font(hp.add_run('　%d 条' % len(rows)), '思源宋体 CN', 7.5, False, LGREY)

        ncol = 4
        nr = (len(rows) + ncol - 1) // ncol
        tbl = doc.add_table(rows=0, cols=ncol)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        no_borders(tbl)
        for r_ in range(nr):
            row = tbl.add_row()
            row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
            for c in range(ncol):
                k = c * nr + r_
                cell = row.cells[c]
                cell.width = Cm(4.1)
                pc = cell.paragraphs[0]
                pc.paragraph_format.space_after = Pt(1.2)
                pc.paragraph_format.line_spacing = Pt(8.2 * 1.14 * 1.1)
                if k >= len(rows):
                    continue
                it = rows[k]
                link(pc, 'e' + it['no'],
                     [(it['no'] + ' ', '思源宋体 CN', 7.0, False, LGREY),
                      (it['cn'], '思源宋体 CN', 8.2, False, INK)])
    doc.add_page_break()


# ---------------------------------------------------------------- 术语表

TERMS = [
    ('色相', 'hue', '颜色在色相环上的位置，用角度表示（0°–360°）。它是「这是什么颜色」的回答，与明暗、浓淡无关。'
                     '同一色相在不同明度下仍被认作同一种颜色，改变色相则等于换了一种颜色。'),
    ('明度', 'value / lightness', '颜色的明暗程度，0% 为黑、100% 为白。它决定形体与层次，也是黑白复印时唯一保留的信息。'
                                   '两个色相对立但明度相同的色块，边界会显得发颤（等明度震颤）。'),
    ('纯度', 'chroma / saturation', '颜色的浓淡，0% 为灰、100% 为最纯。中文里「饱和度」「彩度」常混用，'
                                    '严格说彩度（chroma）是绝对量，饱和度（saturation）是相对明度的比例；本册取后者，按 HSL 计算。'),
    ('色相环', 'colour wheel', '把色相首尾相接排成的一圈，十二分区或二十四分区最常见。红黄蓝（RYB，画家用）与红绿蓝（RGB，屏幕用）'
                               '两套环给出的对位关系不同，谈互补色时应说明依据哪一套。'),
    ('HSL / HSV', 'hue, saturation, lightness / value', '把颜色拆成色相、纯度、明度三个量的记法。HSL 的 L=50% 是最纯的色，'
                                                        'HSV 的 V=100% 是最亮的色；同一色值在两套记法下的数值不同，换算时须注意。'),
    ('互补色', 'complementary', '色相环上正对的一对，相隔 180°。它制造最强的边界感，也最容易互相消解，'
                                '因此实际使用多为一主一辅、七三或八二分。'),
    ('同类色', 'analogous', '色相环上相邻的色相，通常取 30°–60° 扇区。它形成和声而非对立，'
                            '是最不容易出错的配色，也最容易因纯度与明度过于接近而发灰。'),
    ('三色组', 'triadic', '色相环上等距三点，相隔 120°。三色纯度接近时互不退让，必须靠面积与纯度分主次；'
                          '等距是色相上的均衡，不等于视觉重量均衡。'),
    ('色温', 'colour temperature / CCT', '光源颜色的物理量，单位开尔文（K）。数值越低越偏橙（烛光约 1800K、钨丝约 3200K），'
                                          '越高越偏蓝（正午日光约 5500K、阴天约 6500K）。它可测量，与「冷暖」的心理判断不是一回事。'),
    ('白平衡', 'white balance', '让中性色在画面里回到中性的校正。做法是给红、绿、蓝三个通道各乘一个系数，'
                                '使已知的白（或灰）在三通道上相等；系数取错，整幅就会偏色。'),
    ('色偏', 'colour cast', '整幅或某一片区域朝某一色相偏移。它可能来自光源（混合光）、镜头（镀膜）、'
                            '传感器（白平衡）或后期（曲线未中和）。判断方法是找画面里本应中性的物体看其三通道是否相等。'),
    ('色域', 'gamut', '一个设备或色彩空间能够表示的颜色范围。sRGB 最窄、Rec.709 与之接近、DCI-P3 更宽、Rec.2020 更宽；'
                      '色域外的颜色只能被压缩或裁切，压缩方式（gamut mapping）决定失真形态。'),
    ('色彩空间', 'colour space', '颜色数值与可见色之间的对应规则，包含原色坐标、白点与传递函数。'
                                 '同一组 RGB 数值在不同空间里代表不同颜色，交付时必须连同空间一起标注。'),
    ('伽马', 'gamma', '数值与亮度之间的幂次关系，用于补偿显示与感知的非线性。伽马偏高画面变暗、暗部层次被压缩，'
                      '偏低则发灰、亮部发闷。它与「对比度」不是同一件事：伽马改的是曲线形状，对比改的是曲线斜率。'),
    ('对比度', 'contrast', '画面最亮与最暗之间的跨度。提高对比会同时压缩两端层次，降低对比则让中间调变平；'
                           '本册多数条目把对比与曲线分开调，避免一端变化牵动另一端。'),
    ('曲线', 'curves', '以输入亮度为横轴、输出亮度为纵轴的映射。S 形曲线加对比、反 S 形降对比；'
                       '曲线上提或下压某一段，可以在不改变整体曝光的前提下只动某一亮度区。'),
    ('提升与压暗', 'lift / gamma / gain', '调色里最常用的三段控制：lift 抬黑场、gamma 动中间调、gain 压白场。'
                                          '它们也是 CDL（色彩决定表）的标准参数，可与胶片冲印的对应关系对照。'),
    ('分离色调', 'split toning', '给高光与阴影分别染色，形成冷暖分离。它是黑白摄影手工上色的数字化延续，'
                                 '也是电影调色里建立「时间感」最省力的手段。'),
    ('渐变映射', 'gradient map', '按亮度把画面重新映射到一条渐变色带上，暗部取色带左端、亮部取右端。'
                                 '它能把任意底图压成指定色域，代价是原有色彩关系被整体替换。'),
    ('双色调', 'duotone', '用两种油墨或两个通道构成整幅画面，第三色由叠印产生。数字做法是给灰阶图加两条色彩曲线，'
                          '或把两个通道分别映射到两个色相。'),
    ('量化', 'posterize', '把连续的亮度或色相切成有限档数，如 8 级、16 级。档数越少色块越大，'
                          '在缓变区域（天空、墙面）最容易出现阶梯与色带。'),
    ('选择性饱和度', 'selective saturation', '只对某一色相区间加减纯度，其余不动。它是保护肤色最常用的手段，'
                                             '也是「只让红色跳出来」这类效果的做法；区间边界没羽化时会出现硬边。'),
    ('调色板映射', 'palette mapping', '把画面颜色按最近邻吸附到一组指定色上。它产生的是「限色」效果，'
                                      '而不是「调色」效果——颜色被替换而非被移动，因此必须保护肤色与高光。'),
    ('暗角', 'vignette', '画面四角压暗，用于把视线收向中心。压得过重会读成镜头缺陷；'
                         '本册暗角按椭圆遮罩做，边界羽化，不改变中心区域。'),
    ('颗粒', 'grain', '模拟胶片的随机噪点。它给数字画面增加「物质感」，也用于掩盖色带；'
                      '颗粒过大则读成噪点，与画质问题难以区分。'),
    ('泛光', 'bloom', '让高光向外溢出一圈柔光，模拟镜头眩光与胶片光晕。它加的是「光的感觉」，'
                      '不提高实际亮度；过量会让高光糊成一片白。'),
    ('色差', 'ΔE', '两个颜色在感知上的距离，ΔE 小于 1–2 时肉眼基本看不出差别。'
                   '它是判断「这条配色是否与那条重复」的量化依据，本册的去重校验即以结构相似度与主色距离并看。'),
    ('显色指数', 'CRI / TLCI', '衡量光源还原物体颜色的能力，满分 100。CRI 针对一般照明，TLCI 针对摄像机；'
                                '两者低的光源会让同一组色卡在不同场景里「变色」，是人像与商品拍摄的隐性风险。'),
    ('色彩管理', 'ICC / colour management', '用配置文件描述设备的色彩行为，使颜色在拍摄、显示、印刷之间可预测地传递。'
                                            '缺少配置时，同一色值在不同设备上会明显偏移，且无法归因。'),
    ('色彩恒常', 'colour constancy', '同一物体在不同光源下仍被认作同一颜色的心理现象。'
                                     '它是「白平衡」之所以有效的前提，也是看图时容易误判的原因——大脑会自动替你把偏色补偿掉。'),
    ('同时对比', 'simultaneous contrast', '同一块颜色因周围颜色不同而看起来不同：放在深底上显亮、放在浅底上显暗，'
                                          '放在暖色旁显冷。它是配色最基础的效应，也是「同一个灰看起来有两个」的原因。'),
    ('LUT', 'look-up table', '把一组输入色值映射到输出色值的查表。它可以是技术性的（空间转换），'
                             '也可以是风格性的（某片的「看感」）；风格 LUT 换底图后仍保留关系，但不保证肤色成立。'),
]


def terms_section(doc):
    doc.add_page_break()
    p = para(doc, '术　语　表', '思源黑体 CN', 18, True, WINE, WD_ALIGN_PARAGRAPH.CENTER, after=4)
    bookmark(p, 'terms')
    para(doc, '三十二条　从基础量到工程手段　只解释本册用到的含义',
         '思源宋体 CN', 8.5, False, GREY, WD_ALIGN_PARAGRAPH.CENTER, after=10)
    para(doc, '词条按概念从基础到应用排列：先色相、明度、纯度三个基础量，再色温与色域，再调色手段，最后工程与校验。'
              '释义只写本册语境下的用法，不作百科式展开；需要严格定义时见书末参考文献。',
         '思源宋体 CN', 8.6, False, GREY, WD_ALIGN_PARAGRAPH.JUSTIFY, after=8, line=1.5, indent=0.6)
    for k, (cn, en, body) in enumerate(TERMS, 1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = Pt(8.8 * 1.14 * 1.45)
        p.paragraph_format.left_indent = Cm(1.28)
        p.paragraph_format.first_line_indent = Cm(-1.28)
        set_font(p.add_run('%02d　' % k), '思源宋体 CN', 7.2, False, LGREY)
        set_font(p.add_run(cn), '思源黑体 CN', 9, True, WINE)
        set_font(p.add_run('　' + en + '　'), 'Noto Serif', 7.4, False, GREY)
        set_font(p.add_run(body), '思源宋体 CN', 8.8, False, INK)


# ---------------------------------------------------------------- 索引

def index_table(doc, rows, cols=3, size=8, cellw=5.45, tabpos=3000):
    nr = (len(rows) + cols - 1) // cols
    tbl = doc.add_table(rows=0, cols=cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    no_borders(tbl)
    for r in range(nr):
        row = tbl.add_row()
        for c in range(cols):
            k = c * nr + r
            cell = row.cells[c]
            cell.width = Cm(cellw)
            pc = cell.paragraphs[0]
            pc.paragraph_format.space_after = Pt(1.2)
            pc.paragraph_format.line_spacing = Pt(8.2 * 1.14)
            if k >= len(rows):
                continue
            label, anchor, pg = rows[k]
            dots(pc, tabpos)
            link(pc, anchor, [(label, '思源宋体 CN', size, False, INK)])
            link(pc, anchor, [(None, '思源宋体 CN', size), (str(pg), '思源宋体 CN', size, False, GREY)])


# ---------------------------------------------------------------- 参考文献

REFS = [
    ('色彩理论与教学', [
        'Itten, Johannes. The Art of Color: The Subjective Experience and Objective Rationale of Color. Reinhold, 1961.（中译《色彩艺术》）',
        'Itten, Johannes. The Elements of Color. Van Nostrand Reinhold, 1970.',
        'Albers, Josef. Interaction of Color. Yale University Press, 1963.（中译《色彩构成》）',
        'Munsell, Albert H. A Color Notation. 1905；后由 Munsell Color Company 多次修订。',
        'Gurney, James. Color and Light: A Guide for the Realist Painter. Andrews McMeel, 2010.',
        'Yot, Richard. Light for Visual Artists. Laurence King, 2011.',
    ]),
    ('色彩科学与工程', [
        'Wyszecki, Günther, and W. S. Stiles. Color Science: Concepts and Methods, Quantitative Data and Formulae. 2nd ed. Wiley, 1982.',
        'Fairchild, Mark D. Color Appearance Models. 3rd ed. Wiley, 2013.',
        'Hunt, R. W. G. The Reproduction of Colour. 6th ed. Wiley, 2004.',
        'Schanda, János, ed. Colorimetry: Understanding the CIE System. Wiley, 2007.',
    ]),
    ('影视与影像调色', [
        'Van Hurkman, Alexis. Color Correction Handbook: Professional Techniques for Video and Cinema. 2nd ed. Peachpit, 2013.',
        'Hullfish, Steve. The Art and Technique of Digital Color Correction. Focal Press, 2008.',
        'Haine, Charles. Color Grading 101: Getting Started Color Grading for Editors, Cinematographers, Directors, and Aspiring Colorists. Routledge, 2019.',
        'Brown, Blain. Cinematography: Theory and Practice. 3rd ed. Focal Press, 2016.',
        'Block, Bruce. The Visual Story: Creating the Visual Structure of Film, TV and Digital Media. 2nd ed. Focal Press, 2007.',
        'Bellantoni, Patti. If It’s Purple, Someone’s Gonna Die: The Power of Color in Visual Storytelling. Focal Press, 2005.',
    ]),
    ('色彩史与文化', [
        'Pastoureau, Michel. Blue: The History of a Color. Princeton University Press, 2001.（法文原著 2000）',
        'Pastoureau, Michel. Black: The History of a Color. Princeton University Press, 2008.',
        'St Clair, Kassia. The Secret Lives of Color. Penguin, 2016.',
        'Finlay, Victoria. Color: A Natural History of the Palette. Random House, 2002.',
        '郭浩、李健明：《中国传统色：故宫里的色彩美学》，中信出版社，2020 年。',
    ]),
    ('体系与工具', [
        'Kobayashi, Shigenobu. Color Image Scale. Kodansha, 1991.',
        'Scandinavian Colour Institute. NCS Colour Atlas. 持续修订版。',
        'Pantone. Formula Guide（ coated / uncoated ）。年度修订。',
    ]),
]

ENTRIES_WEB = [
    ('ColorHexa　色值与配色换算', 'https://www.colorhexa.com/'),
    ('Coolors　配色生成与色板导出', 'https://coolors.co/'),
    ('罗切斯特理工·孟塞尔色彩科学实验室', 'https://www.rit.edu/mcsl/'),
    ('国际照明委员会（CIE）', 'https://cie.co.at/'),
    ('美国电影摄影师协会（ASC）', 'https://theasc.com/'),
]


def refs_section(doc):
    doc.add_page_break()
    p = para(doc, '参考文献与检索入口', '思源黑体 CN', 18, True, WINE, WD_ALIGN_PARAGRAPH.CENTER, after=4)
    bookmark(p, 'refs')
    para(doc, '五类二十余种　只列通行版本　不作引文页码', '思源宋体 CN', 8.5, False, GREY,
         WD_ALIGN_PARAGRAPH.CENTER, after=12)
    para(doc, '本册所述原理多属通行知识，不逐句加注。下列书目分五类：理论与教学、科学与工程、影视调色、色彩史、体系与工具，'
              '供覆核与延伸。凡数值（色相角、色温、ΔE 阈值）可于前两类中核对；凡行业做法可于第三类中对照。',
         '思源宋体 CN', 8.8, False, INK, WD_ALIGN_PARAGRAPH.JUSTIFY, after=8, line=1.45, indent=0.6)

    for title, rows in REFS:
        hp = doc.add_paragraph()
        hp.paragraph_format.space_before = Pt(9)
        hp.paragraph_format.space_after = Pt(2)
        hp.paragraph_format.keep_with_next = True
        set_font(hp.add_run(title), '思源黑体 CN', 10.5, True, WINE)
        for k, s in enumerate(rows, 1):
            rp = doc.add_paragraph()
            rp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            rp.paragraph_format.left_indent = Cm(0.62)
            rp.paragraph_format.first_line_indent = Cm(-0.62)
            rp.paragraph_format.space_before = Pt(0)
            rp.paragraph_format.space_after = Pt(2)
            rp.paragraph_format.line_spacing = Pt(8.2 * 1.14 * 1.32)
            set_font(rp.add_run('%d　' % k), '思源宋体 CN', 8.0, False, LGREY)
            set_font(rp.add_run(s), 'Noto Serif', 8.2, False, INK)

    para(doc, '', after=6)
    hp = doc.add_paragraph()
    hp.paragraph_format.space_before = Pt(10)
    hp.paragraph_format.space_after = Pt(3)
    hp.paragraph_format.keep_with_next = True
    set_font(hp.add_run('常用检索入口'), '思源黑体 CN', 10.5, True, WINE)
    para(doc, '非逐条引用，供换算、取色与对照标准之用。', '思源宋体 CN', 8.4, False, GREY,
         WD_ALIGN_PARAGRAPH.JUSTIFY, after=4, line=1.4, indent=0.6)
    for name, url in ENTRIES_WEB:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Cm(0.62)
        p.paragraph_format.first_line_indent = Cm(-0.62)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.line_spacing = Pt(8.2 * 1.14 * 1.3)
        set_font(p.add_run(name + '　'), '思源宋体 CN', 8.2, False, INK)
        elink(p, url, [(None, '思源宋体 CN', 8.0), (url, 'Noto Serif', 7.8, False, GREY)])

    para(doc, '', after=6)
    para(doc, '以上书目只列通行版本，不作引文页码；正文所据的色值、占比与配方随条目数据文件公开，可逐条复现。',
         '思源宋体 CN', 8.4, False, GREY, WD_ALIGN_PARAGRAPH.JUSTIFY, after=0, line=1.4, indent=0.6)


# ---------------------------------------------------------------- 版式收尾

def full_bleed_cover(doc, path, w_cm=21.0, h_cm=29.7):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before, pf.space_after = Pt(0), Pt(0)
    pf.line_spacing = 1
    run = p.add_run()
    run.add_picture(path, width=Cm(w_cm), height=Cm(h_cm))
    drawing = run._element.find(qn('w:drawing'))
    inline = drawing.find(qn('wp:inline'))
    extent = inline.find('{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent')
    if extent is None:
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


def fix_latin_runs(doc):
    pat = re.compile(r'[\u0100-\u024f]')

    def fix_para(p):
        for r in p.runs:
            t = r.text or ''
            if not pat.search(t):
                continue
            rPr = r._r.get_or_add_rPr()
            rf = rPr.find(qn('w:rFonts'))
            if rf is None:
                rf = OxmlElement('w:rFonts')
                rPr.insert(0, rf)
            rf.set(qn('w:ascii'), 'Noto Serif')
            rf.set(qn('w:hAnsi'), 'Noto Serif')

    for p in doc.paragraphs:
        fix_para(p)
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    fix_para(p)


def main():
    items = load_items()
    texts = load_texts()
    notes = load_notes()

    pm, imap = {}, {}
    if os.path.exists(PAGEMAP):
        raw = json.load(open(PAGEMAP, encoding='utf-8'))
        if 'groups' in raw:
            pm = raw.get('groups', {})
            imap = raw.get('index', {})
        else:
            pm = raw

    done = [it for it in items if it['no'] in texts]
    for it in done:
        it['hex'] = texts[it['no']]['c1']
    print('条目 %d / 释文 %d' % (len(items), len(done)))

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

    run_txt = '色彩与影调 · 128 组配色原理与调色配方'
    hp = sec.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(hp.add_run(run_txt), '思源宋体 CN', 8, False, LGREY)
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = fp.add_run()
    fld = OxmlElement('w:fldSimple')
    fld.set(qn('w:instr'), 'PAGE')
    r._element.addnext(fld)
    set_font(r, '思源宋体 CN', 8, False, LGREY)

    cover = os.environ.get('BOOK_COVER') or os.path.join(BOOK, '03_图版', '封面_A4.jpg')
    if os.path.exists(cover):
        full_bleed_cover(doc, cover)
    else:
        print('缺封面', cover)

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

    copyright_page(doc)
    ai_page(doc)
    daodu_section(doc)
    bianli_section(doc)
    toc_section(doc, pm, imap)

    spectrum_section(doc, done, texts)

    for gi, (gname, lo, hi) in enumerate(GROUPS, 1):
        gkey = gname.replace(' ', '')
        gitems = [it for it in done if it['grp'] == gkey]
        if not gitems:
            print('空组', gname)
            continue
        divider(doc, gname, gitems, notes.get(gkey, ''), bname='g%02d' % gi)
        doc.add_page_break()
        for k, it in enumerate(gitems):
            entry(doc, it, texts[it['no']], first=(k == 0))

    terms_section(doc)

    # 色值索引：按主色十六进制排序，可由一个色值反查条目
    doc.add_page_break()
    p = para(doc, '色值索引', '思源黑体 CN', 18, True, WINE, WD_ALIGN_PARAGRAPH.CENTER, after=4)
    bookmark(p, 'idx0')
    para(doc, '按主色十六进制排序　色块可点击　右为条目所在页', '思源宋体 CN', 8.5, False, GREY,
         WD_ALIGN_PARAGRAPH.CENTER, after=10)
    hrows = sorted(((it['hex'].upper().lstrip('#'), it['no'], it['cn']) for it in done))
    index_table(doc, [('%s　%s' % (h, cn), 'e' + no, imap.get(no, '—')) for h, no, cn in hrows],
                cols=3, size=7.6, cellw=5.4, tabpos=2900)

    doc.add_page_break()
    p = para(doc, '条目索引', '思源黑体 CN', 18, True, WINE, WD_ALIGN_PARAGRAPH.CENTER, after=4)
    bookmark(p, 'idx1')
    para(doc, '按序号排列　名称可点击　右为条目所在页', '思源宋体 CN', 8.5, False, GREY,
         WD_ALIGN_PARAGRAPH.CENTER, after=10)
    index_table(doc, [('%s %s' % (it['no'], it['cn']), 'e' + it['no'], imap.get(it['no'], '—'))
                      for it in done])

    doc.add_page_break()
    p = para(doc, '西文索引', '思源黑体 CN', 18, True, WINE, WD_ALIGN_PARAGRAPH.CENTER, after=4)
    bookmark(p, 'idx2')
    para(doc, '按英文名排列　名称可点击　右为条目所在页', '思源宋体 CN', 8.5, False, GREY,
         WD_ALIGN_PARAGRAPH.CENTER, after=10)
    erows = sorted(((texts[it['no']]['en'], it['no'], it['cn']) for it in done), key=lambda x: x[0].lower())
    index_table(doc, [('%s　%s' % (en, cn), 'e' + no, imap.get(no, '—')) for en, no, cn in erows],
                size=7.2, tabpos=2900)

    refs_section(doc)

    fix_latin_runs(doc)
    doc.save(OUT)
    print('done', OUT, '%.1f MB' % (os.path.getsize(OUT) / 1048576), '条数', len(done))


if __name__ == '__main__':
    main()
