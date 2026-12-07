# -*- coding: utf-8 -*-
"""python-docx 小工具箱：中文排版常用操作。

pdf2word 的自动重排用它；需要手工精修版面时，也可以在自己的脚本里
`from pdf2word.docxkit import *` 直接使用。

约定：
- 字号单位 pt，长度单位 cm（除非参数名带 _pt）。
- add_runs() 的文本里 [[...]] 表示着重号（字下加点），{{...}} 表示下划线。
- 保存前务必 save(doc, path)：它会把 XML 子元素排成 OOXML 规定顺序，避免 Word 报"文件损坏"。
"""
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

__all__ = [
    'Document', 'Pt', 'Cm', 'RGBColor', 'WD_ALIGN_PARAGRAPH', 'WD_LINE_SPACING',
    'WD_TAB_ALIGNMENT', 'WD_BREAK', 'WD_TABLE_ALIGNMENT', 'WD_ALIGN_VERTICAL', 'qn', 'OxmlElement',
    'new_document', 'set_page', 'set_run_font', 'emphasize', 'add_runs', 'para', 'blank_lines',
    'header_text', 'footer_page_number', 'set_cell_borders', 'no_table_borders', 'cell_text',
    'set_row_height', 'set_col_widths', 'add_table', 'picture', 'underline_blank', 'page_break',
    'normalize', 'save', 'PT_PER_CM',
]

PT_PER_CM = 72 / 2.54


def _rfonts(rPr):
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    return rFonts


def new_document(font='宋体', size=12):
    """新建文档：Normal 样式设为中文字体，关闭中英文自动间距（保持与原 PDF 同宽换行）。"""
    doc = Document()
    normal = doc.styles['Normal']
    normal.font.name = font
    normal.font.size = Pt(size)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    rpr = normal.element.get_or_add_rPr()
    rf = _rfonts(rpr)
    for k in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rf.set(qn(k), font)
    ppr = normal.element.get_or_add_pPr()
    for tag in ('w:autoSpaceDE', 'w:autoSpaceDN'):
        el = OxmlElement(tag)
        el.set(qn('w:val'), '0')
        ppr.append(el)
    pf = normal.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    return doc


def set_page(doc, width_cm=21.0, height_cm=29.7, top=2.0, bottom=2.0, left=2.5, right=2.5,
             header=1.0, footer=1.0):
    for sec in doc.sections:
        sec.page_width = Cm(width_cm)
        sec.page_height = Cm(height_cm)
        sec.top_margin = Cm(top)
        sec.bottom_margin = Cm(bottom)
        sec.left_margin = Cm(left)
        sec.right_margin = Cm(right)
        sec.header_distance = Cm(header)
        sec.footer_distance = Cm(footer)
    return doc.sections[0]


def set_run_font(run, name='宋体', size=12, bold=False, color=None, italic=False, underline=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bool(bold)
    if italic:
        run.font.italic = True
    if underline:
        run.font.underline = True
    if color is not None:
        run.font.color.rgb = RGBColor(*color)
    rf = _rfonts(run._element.get_or_add_rPr())
    for k in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rf.set(qn(k), name)
    return run


def emphasize(run, val='underDot'):
    """着重号（字下加点），Word 里"字体 → 着重号"可一键取消。
    用 underDot 而不是 dot：dot 在 LibreOffice 里会画到字上方。"""
    rPr = run._element.get_or_add_rPr()
    em = OxmlElement('w:em')
    em.set(qn('w:val'), val)
    rPr.append(em)
    lang = OxmlElement('w:lang')
    lang.set(qn('w:val'), 'en-US')
    lang.set(qn('w:eastAsia'), 'zh-CN')
    rPr.append(lang)
    return run


def add_runs(par, text, font='宋体', size=12, bold=False, color=None):
    """按标记拆 run：[[着重号]]、{{下划线}}。"""
    i, buf, emph, under = 0, '', False, False

    def flush():
        nonlocal buf
        if buf:
            r = set_run_font(par.add_run(buf), font, size, bold, color, underline=under)
            if emph:
                emphasize(r)
            buf = ''
    while i < len(text):
        tok = text[i:i + 2]
        if tok in ('[[', ']]', '{{', '}}'):
            flush()
            if tok == '[[':
                emph = True
            elif tok == ']]':
                emph = False
            elif tok == '{{':
                under = True
            else:
                under = False
            i += 2
        else:
            buf += text[i]
            i += 1
    flush()
    return par


def para(doc_or_cell, text='', font='宋体', size=12, bold=False, align=None, line=20,
         before=0, after=0, indent=None, left_indent=None, keep_with_next=False, color=None):
    """加一段。line=行距（磅，固定值）；indent=首行缩进（磅）；left_indent=左缩进（磅）。"""
    p = doc_or_cell.add_paragraph()
    pf = p.paragraph_format
    if line:
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(line)
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if align is not None:
        p.alignment = align
    if indent:
        pf.first_line_indent = Pt(indent)
    if left_indent:
        pf.left_indent = Pt(left_indent)
    if keep_with_next:
        pf.keep_with_next = True
    if text:
        add_runs(p, text, font, size, bold, color)
    return p


def blank_lines(doc, n, line=20):
    """答题空白：n 个空行。"""
    for _ in range(n):
        para(doc, '', line=line)


def page_break(doc):
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def _bottom_border(p, sz=8, space=1):
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    b = OxmlElement('w:bottom')
    b.set(qn('w:val'), 'single')
    b.set(qn('w:sz'), str(sz))
    b.set(qn('w:space'), str(space))
    b.set(qn('w:color'), '000000')
    pBdr.append(b)
    pPr.append(pBdr)


def header_text(doc, text, font='宋体', size=9, align=WD_ALIGN_PARAGRAPH.LEFT, rule=True):
    """页眉文字，rule=True 时下面加一条横线（学习单常见）。"""
    for sec in doc.sections:
        hp = sec.header.paragraphs[0]
        hp.alignment = align
        hp.paragraph_format.space_before = Pt(0)
        hp.paragraph_format.space_after = Pt(0)
        add_runs(hp, text, font, size)
        if rule:
            _bottom_border(hp)
        else:  # Word 默认页眉样式可能自带横线，显式去掉
            pPr = hp._p.get_or_add_pPr()
            pBdr = OxmlElement('w:pBdr')
            b = OxmlElement('w:bottom')
            b.set(qn('w:val'), 'nil')
            pBdr.append(b)
            pPr.append(pBdr)


def footer_page_number(doc, size=9, align=WD_ALIGN_PARAGRAPH.CENTER):
    for sec in doc.sections:
        fp = sec.footer.paragraphs[0]
        fp.alignment = align
        r = fp.add_run()
        set_run_font(r, '宋体', size)
        for kind, txt in (('begin', None), (None, 'PAGE'), ('end', None)):
            if kind:
                el = OxmlElement('w:fldChar')
                el.set(qn('w:fldCharType'), kind)
            else:
                el = OxmlElement('w:instrText')
                el.set(qn('xml:space'), 'preserve')
                el.text = txt
            r._r.append(el)


def set_cell_borders(cell, sz=6, color='000000', edges=('top', 'left', 'bottom', 'right'), val='single'):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn('w:tcBorders'))
    if borders is None:
        borders = OxmlElement('w:tcBorders')
        tcPr.append(borders)
    for edge in edges:
        el = OxmlElement('w:' + edge)
        el.set(qn('w:val'), val)
        el.set(qn('w:sz'), str(sz))
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), color)
        borders.append(el)


def no_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement('w:' + edge)
        el.set(qn('w:val'), 'nil')
        borders.append(el)
    tblPr.append(borders)


def cell_text(cell, text, size=12, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, font='宋体',
              line=None, valign=WD_ALIGN_VERTICAL.TOP, color=None):
    """把多行文字（\\n 分隔）写进单元格。"""
    cell.vertical_alignment = valign
    for k, ln in enumerate(text.split('\n')):
        p = cell.paragraphs[0] if k == 0 else cell.add_paragraph()
        p.alignment = align
        pf = p.paragraph_format
        pf.space_before = Pt(1)
        pf.space_after = Pt(1)
        if line:
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(line)
        add_runs(p, ln, font, size, bold, color)
    return cell


def set_row_height(row, cm, rule='atLeast'):
    trPr = row._tr.get_or_add_trPr()
    h = OxmlElement('w:trHeight')
    h.set(qn('w:val'), str(int(cm * 567)))
    h.set(qn('w:hRule'), rule)
    trPr.append(h)


def set_col_widths(table, widths_cm):
    table.autofit = False
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.append(tblW)
    tblW.set(qn('w:type'), 'dxa')
    tblW.set(qn('w:w'), str(int(sum(widths_cm) * 567)))
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    tblPr.append(layout)
    for row in table.rows:
        for idx, w in enumerate(widths_cm):
            if idx < len(row.cells):
                row.cells[idx].width = Cm(w)
    grid = tbl.find(qn('w:tblGrid'))
    if grid is not None:
        for idx, gc in enumerate(grid.findall(qn('w:gridCol'))):
            if idx < len(widths_cm):
                gc.set(qn('w:w'), str(int(widths_cm[idx] * 567)))


def add_table(doc, rows, widths_cm, heights_cm=None, size=12, align=WD_ALIGN_PARAGRAPH.CENTER,
              valign=WD_ALIGN_VERTICAL.CENTER, borders=True, indent_cm=0):
    """rows: 二维列表，单元格文字可含 \\n 和 [[ ]]。返回 table。"""
    t = doc.add_table(rows=len(rows), cols=len(widths_cm))
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_col_widths(t, widths_cm)
    if indent_cm:
        ind = OxmlElement('w:tblInd')
        ind.set(qn('w:w'), str(int(indent_cm * 567)))
        ind.set(qn('w:type'), 'dxa')
        t._tbl.tblPr.append(ind)
    if not borders:
        no_table_borders(t)
    for ri, row in enumerate(rows):
        if heights_cm:
            set_row_height(t.rows[ri], heights_cm[ri])
        for ci, val in enumerate(row):
            c = t.cell(ri, ci)
            if borders:
                set_cell_borders(c)
            cell_text(c, val or '', size=size, align=align, valign=valign)
    return t


def picture(doc, path, width_cm, align=WD_ALIGN_PARAGRAPH.LEFT, left_indent_pt=0, before=0, after=0):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if left_indent_pt:
        pf.left_indent = Pt(left_indent_pt)
    p.add_run().add_picture(path, width=Cm(width_cm))
    return p


def underline_blank(par, n_chars, font='宋体', size=12):
    """下划线填空：n 个全角空格加下划线（Word 行尾也会显示）。"""
    return set_run_font(par.add_run('　' * max(1, n_chars)), font, size, underline=True)


# ---------- OOXML 子元素顺序规范化 ----------
_ORDERS = {
    'pPr': ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl',
            'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens',
            'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN',
            'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing',
            'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment',
            'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'],
    'rPr': ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike',
            'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish',
            'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight',
            'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang',
            'eastAsianLayout', 'specVanish', 'oMath'],
    'tcPr': ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap',
             'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark', 'headers'],
    'tblPr': ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize',
              'tblStyleColBandSize', 'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders',
              'shd', 'tblLayout', 'tblCellMar', 'tblLook', 'tblCaption', 'tblDescription'],
    'trPr': ['cnfStyle', 'divId', 'gridBefore', 'gridAfter', 'wBefore', 'wAfter', 'cantSplit',
             'trHeight', 'tblHeader', 'tblCellSpacing', 'jc', 'hidden'],
}
_W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def normalize(root):
    for el in root.iter():
        tag = el.tag
        if not isinstance(tag, str) or not tag.startswith(_W):
            continue
        order = _ORDERS.get(tag[len(_W):])
        if not order:
            continue
        idx = {n: i for i, n in enumerate(order)}
        kids = list(el)

        def key(c):
            t = c.tag
            return idx.get(t[len(_W):], len(order)) if isinstance(t, str) and t.startswith(_W) else len(order)
        ordered = sorted(kids, key=key)  # 稳定排序，同名元素保持原顺序
        if ordered != kids:
            for c in kids:
                el.remove(c)
            for c in ordered:
                el.append(c)


def save(doc, path):
    normalize(doc.element)
    for s in doc.sections:
        normalize(s.header._element)
        normalize(s.footer._element)
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    doc.save(path)
    return path
