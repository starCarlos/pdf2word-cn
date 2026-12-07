# -*- coding: utf-8 -*-
import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

import fixtures as F
from pdf2word import pdf_to_docx, inspect_pdf
from pdf2word.office import find_soffice


@pytest.fixture(scope='module')
def converted(tmp_path_factory):
    d = tmp_path_factory.mktemp('ws')
    pdf = F.make_worksheet(d / 'ws.pdf')
    rep = pdf_to_docx(str(pdf), str(d / 'ws.docx'))
    return pdf, rep, Document(rep['output'])


def runs_where(doc, pred):
    return [r for p in doc.paragraphs for r in p.runs if pred(r)]


def body_text(doc):
    return '\n'.join(p.text for p in doc.paragraphs)


def test_report(converted):
    _, rep, _ = converted
    assert rep['pages'] == 2
    assert rep['tables'] == 1
    assert rep['emphasis'] == len(F.EMPH_LINE[1])
    assert rep['blanks'] == 3
    assert rep['header'] == F.HEADER


def test_all_text_kept(converted):
    _, _, doc = converted
    text = body_text(doc).replace('\t', '')
    for s in (F.TITLE, F.PARA, ''.join(F.EMPH_LINE), ''.join(F.BOLD_LINE), ''.join(F.RED_LINE), F.PAGE2):
        assert s in text


def test_wrapped_lines_merge_into_one_paragraph(converted):
    _, _, doc = converted
    paras = [p for p in doc.paragraphs if F.PARA[:10] in p.text]
    assert len(paras) == 1 and paras[0].text == F.PARA
    assert abs(paras[0].paragraph_format.first_line_indent.pt - 24) < 1


def test_title_centered_16pt(converted):
    _, _, doc = converted
    p = next(p for p in doc.paragraphs if p.text == F.TITLE)
    assert p.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert p.runs[0].font.size.pt == 16


def test_emphasis_marks(converted):
    _, _, doc = converted
    em = runs_where(doc, lambda r: r._r.rPr is not None and r._r.rPr.find(qn('w:em')) is not None)
    assert ''.join(r.text for r in em) == F.EMPH_LINE[1]
    assert em[0]._r.rPr.find(qn('w:em')).get(qn('w:val')) == 'underDot'


def test_stroked_text_becomes_bold(converted):
    _, _, doc = converted
    bold = ''.join(r.text for r in runs_where(doc, lambda r: r.bold))
    assert F.BOLD_LINE[1] in bold
    assert F.BOLD_LINE[0] not in bold


def test_red_text(converted):
    _, _, doc = converted
    red = runs_where(doc, lambda r: r.font.color is not None and r.font.color.rgb is not None
                     and str(r.font.color.rgb) == 'FF0000')
    assert ''.join(r.text for r in red) == F.RED_LINE[1]


def test_underline_blanks(converted):
    _, _, doc = converted
    name = next(p for p in doc.paragraphs if p.text.startswith('班级'))
    assert sum(1 for r in name.runs if r.underline) == 2
    assert name.runs[-1].underline and name.runs[-1].text == '\t'   # 居中行的行尾填空也要能显示
    tail = next(p for p in doc.paragraphs if p.text.startswith('（2）四分之一'))
    last = tail.runs[-1]
    assert last.underline and last.text == '\t'   # 行尾填空用带下划线的制表符
    assert len(tail.paragraph_format.tab_stops) == 1


def test_table_rebuilt(converted):
    _, _, doc = converted
    assert len(doc.tables) == 1
    t = doc.tables[0]
    assert [[c.text for c in row.cells] for row in t.rows] == [list(r) for r in F.TABLE]


def test_header_rule_and_page_number(converted):
    _, _, doc = converted
    sec = doc.sections[0]
    hp = sec.header.paragraphs[0]
    assert hp.text == F.HEADER
    assert hp._p.pPr.find(qn('w:pBdr')) is not None
    instr = [e.text for e in sec.footer._element.iter(qn('w:instrText'))]
    assert any('PAGE' in (t or '') for t in instr)
    assert '— 1 —' not in body_text(doc)


def test_page_break_at_original_page(converted):
    _, _, doc = converted
    p = next(p for p in doc.paragraphs if p.text == F.PAGE2)
    assert p.paragraph_format.page_break_before


def test_page_geometry(converted):
    _, _, doc = converted
    sec = doc.sections[0]
    assert abs(sec.left_margin.pt - F.LEFT) < 1
    assert abs(sec.page_width.pt - F.W) < 1


def test_no_page_breaks_option(tmp_path):
    pdf = F.make_worksheet(tmp_path / 'ws.pdf')
    rep = pdf_to_docx(str(pdf), str(tmp_path / 'nb.docx'), page_breaks=False)
    doc = Document(rep['output'])
    assert not any(p.paragraph_format.page_break_before for p in doc.paragraphs)


def test_default_output_never_overwrites(tmp_path, monkeypatch):
    # 临时目录里的 PDF 会输出到当前目录（为微信等临时文件设计），所以先切到 tmp_path
    monkeypatch.chdir(tmp_path)
    pdf = F.make_worksheet(tmp_path / 'ws.pdf')
    a = pdf_to_docx(str(pdf))['output']
    b = pdf_to_docx(str(pdf))['output']
    assert a != b and a.endswith('ws.docx') and b.endswith('ws-pdf2word.docx')


def test_inspect(tmp_path):
    pdf = F.make_worksheet(tmp_path / 'ws.pdf')
    rep = inspect_pdf(str(pdf), str(tmp_path / 'insp'))
    assert rep['pages'] == 2 and len(rep['page_images']) == 2
    txt = open(rep['structure'], encoding='utf-8').read()
    assert '[每][份]' in txt and 'T bbox=' in txt


@pytest.mark.skipif(not find_soffice(), reason='需要 LibreOffice')
def test_check_roundtrip(converted, tmp_path):
    from pdf2word import check
    pdf, rep, _ = converted
    res = check(str(pdf), rep['output'], str(tmp_path / 'chk'))
    assert res['original_pages'] == res['docx_pages'] == 2
    assert res['text_similarity'] > 0.97
