# -*- coding: utf-8 -*-
import pypdfium2 as pdfium
import pytest
from PIL import Image

import fixtures as F
from pdf2word import pdf_to_images, images_to_pdf, office_to_pdf
from pdf2word.cli import main
from pdf2word.convert import parse_pages
from pdf2word.office import find_soffice


def test_parse_pages():
    assert parse_pages(None, 4) == [0, 1, 2, 3]
    assert parse_pages('1-2,4', 4) == [0, 1, 3]
    assert parse_pages('3-', 5) == [2, 3, 4]
    assert parse_pages('9', 3) == []


def test_pdf_to_images(tmp_path):
    pdf = F.make_worksheet(tmp_path / 'ws.pdf')
    outs = pdf_to_images(str(pdf), str(tmp_path / 'img'), dpi=72)
    assert len(outs) == 2
    im = Image.open(outs[0])
    assert abs(im.width - 595) <= 1 and abs(im.height - 842) <= 1
    jpg = pdf_to_images(str(pdf), str(tmp_path / 'jpg'), dpi=144, fmt='jpg', pages='2')
    assert len(jpg) == 1 and jpg[0].endswith('-p02.jpg')
    assert abs(Image.open(jpg[0]).width - 1191) <= 2


def test_images_to_pdf(tmp_path):
    imgs = F.make_images(tmp_path)
    out = images_to_pdf([str(p) for p in imgs], str(tmp_path / 'out.pdf'))
    doc = pdfium.PdfDocument(out)
    assert len(doc) == 3
    a4 = images_to_pdf([str(tmp_path)], str(tmp_path / 'a4.pdf'), page_size='A4', margin_mm=10)
    d = pdfium.PdfDocument(a4)
    assert len(d) == 3
    w, h = d[0].get_size()
    assert abs(min(w, h) - 595.3) < 1 and abs(max(w, h) - 841.9) < 1


def test_cli_roundtrip(tmp_path, capsys):
    pdf = F.make_worksheet(tmp_path / 'ws.pdf')
    assert main(['pdf2img', str(pdf), '-d', str(tmp_path / 'p'), '--dpi', '50']) == 0
    assert main(['img2pdf', str(tmp_path / 'p'), '-o', str(tmp_path / 'back.pdf')]) == 0
    assert len(pdfium.PdfDocument(str(tmp_path / 'back.pdf'))) == 2
    assert main([str(pdf), '-o', str(tmp_path / 'ws.docx')]) == 0      # 默认子命令 docx
    assert (tmp_path / 'ws.docx').exists()
    assert main(['pdf2img', str(tmp_path / 'missing.pdf')]) == 2       # 错误时返回码 2，不抛异常
    capsys.readouterr()


@pytest.mark.skipif(not find_soffice(), reason='需要 LibreOffice')
def test_office_to_pdf(tmp_path):
    from pdf2word import pdf_to_docx
    pdf = F.make_worksheet(tmp_path / 'ws.pdf')
    docx = pdf_to_docx(str(pdf), str(tmp_path / '中文 名.docx'))['output']
    outs = office_to_pdf([docx], str(tmp_path / 'out'))
    assert outs[0].endswith('中文 名.pdf')
    assert len(pdfium.PdfDocument(outs[0])) == 2
