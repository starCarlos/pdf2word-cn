# -*- coding: utf-8 -*-
import pypdfium2 as pdfium
import pytest

import fixtures as F
from pdf2word import merge, split, extract, rotate, extract_text
from pdf2word.cli import main


@pytest.fixture
def ws(tmp_path):
    return str(F.make_worksheet(tmp_path / 'ws.pdf'))


def pages(path):
    return len(pdfium.PdfDocument(path))


def page_text(path, i):
    return pdfium.PdfDocument(path)[i].get_textpage().get_text_range()


def test_merge_with_ranges(ws, tmp_path):
    out = str(tmp_path / 'm.pdf')
    rep = merge([ws, ws + ':2', ws + ':1'], out)
    assert rep['pages'] == pages(out) == 4
    assert F.PAGE2 in page_text(out, 2)
    assert F.TITLE in page_text(out, 3)


def test_split_every_page_and_ranges(ws, tmp_path):
    rep = split(ws, str(tmp_path / 's'))
    assert rep['count'] == 2 and all(pages(p) == 1 for p in rep['outputs'])
    assert rep['outputs'][1].endswith('ws-p2.pdf')
    merged = merge([ws, ws], str(tmp_path / 'four.pdf'))['output']
    rep = split(merged, str(tmp_path / 'r'), ranges='1-3;4')
    assert [pages(p) for p in rep['outputs']] == [3, 1]
    rep = split(merged, str(tmp_path / 'e'), every=3)
    assert [pages(p) for p in rep['outputs']] == [3, 1]


def test_extract(ws, tmp_path):
    out = str(tmp_path / 'p2.pdf')
    extract(ws, out, '2')
    assert pages(out) == 1 and F.PAGE2 in page_text(out, 0)
    with pytest.raises(ValueError):
        extract(ws, out, '9')


def test_rotate_in_place(ws):
    rotate(ws, ws, 90, '1')
    d = pdfium.PdfDocument(ws)
    assert d[0].get_rotation() == 90 and d[1].get_rotation() == 0
    d.close()
    rotate(ws, ws, 270)
    d = pdfium.PdfDocument(ws)
    assert [d[i].get_rotation() for i in range(2)] == [0, 270]


def test_extract_text(ws, tmp_path):
    text = extract_text(ws)
    assert F.TITLE in text and F.PAGE2 in text and '\f' in text
    rep = extract_text(ws, str(tmp_path / 'a.txt'), pages='2')
    assert rep['pages'] == 1
    assert F.PAGE2 in open(rep['output'], encoding='utf-8').read()


def test_cli(ws, tmp_path, capsys):
    assert main(['merge', ws, ws, '-o', str(tmp_path / 'm.pdf')]) == 0
    assert main(['split', str(tmp_path / 'm.pdf'), '-n', '2', '-d', str(tmp_path / 's')]) == 0
    assert main(['extract', ws, '1', '-o', str(tmp_path / 'e.pdf')]) == 0
    assert main(['rotate', ws, '-a', '180', '-o', str(tmp_path / 'r.pdf')]) == 0
    capsys.readouterr()
    assert main(['text', ws, '-p', '1']) == 0
    assert F.TITLE in capsys.readouterr().out
