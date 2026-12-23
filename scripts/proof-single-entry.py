# -*- coding: utf-8 -*-
"""试排：只把指定条目按「画面在上、正文在下」排出来，用于看版式，不进正式书。"""
import importlib.util, json, os, sys
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm

HERE = os.path.dirname(os.path.abspath(__file__))
BOOK = os.environ.get('CTA_BOOK') or os.path.join(
    os.path.dirname(HERE), 'books', 'film')
spec = importlib.util.spec_from_file_location('bk', os.path.join(HERE, '排版_影片.py'))
bk = importlib.util.module_from_spec(spec)
spec.loader.exec_module(bk)

items = bk.load_items()
by_no = {it['no']: it for it in items}
sp = json.load(open(bk.SRC_PAGEMAP, encoding='utf-8'))['index']
gidx = {}
for i, (g, a, b) in enumerate(bk.GROUPS, 1):
    gidx[g] = i

want = sys.argv[1:] or ['001', '085']

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.top_margin, sec.bottom_margin = Cm(1.9), Cm(1.8)
sec.left_margin, sec.right_margin = Cm(2.0), Cm(2.0)
st = doc.styles['Normal']
st.font.name = '思源宋体 CN'
st.font.size = 9
st.element.rPr.rFonts.set(qn('w:eastAsia'), '思源宋体 CN')
hp = sec.header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
bk.set_font(hp.add_run('影片片单 · 与《色彩与影调》128 条对照'), '思源宋体 CN', 8, False, bk.LGREY)

for k, n in enumerate(want):
    it = by_no[n]
    bk.entry(doc, it, sp.get(n, 0), gidx[it['grp']], newpage=(k > 0))

out = os.path.join(os.environ['TEMP'], '试排_画面.docx')
doc.save(out)
print('save', out)
