# -*- coding: utf-8 -*-
"""常用 PDF 页面操作：合并、拆分、按页提取、旋转、提取文字（基于 pypdfium2，无损，不重新渲染）。"""
import os

from .convert import parse_pages


def _open(path, password=None):
    import pypdfium2 as pdfium
    return pdfium.PdfDocument(path, password=password)


def _split_spec(item):
    """'a.pdf:1-3,5' → ('a.pdf', '1-3,5')；Windows 盘符 'C:\\x.pdf' 不当作分隔符。"""
    head, sep, tail = item.rpartition(':')
    if sep and head and tail and all(ch.isdigit() or ch in ',-' for ch in tail):
        return head, tail
    return item, None


def merge(inputs, output, password=None):
    """按顺序合并多个 PDF。每个输入可写成 'file.pdf:1-3,5' 只取部分页。"""
    import pypdfium2 as pdfium
    out = pdfium.PdfDocument.new()
    total = 0
    for item in inputs:
        path, spec = _split_spec(item)
        src = _open(path, password)
        idx = parse_pages(spec, len(src))
        out.import_pages(src, pages=idx, index=total)
        total += len(idx)
    if not total:
        raise ValueError('没有可合并的页面')
    _save(out, output)
    return {'output': output, 'pages': total}


def extract(pdf, output, pages, password=None):
    """把指定页（如 '2-4,7'）另存为新 PDF。"""
    import pypdfium2 as pdfium
    src = _open(pdf, password)
    idx = parse_pages(pages, len(src))
    if not idx:
        raise ValueError('页码范围为空：%s' % pages)
    out = pdfium.PdfDocument.new()
    out.import_pages(src, pages=idx)
    _save(out, output)
    return {'output': output, 'pages': len(idx)}


def split(pdf, outdir=None, every=1, ranges=None, password=None):
    """拆分：默认每页一个文件；every=N 每 N 页一个；ranges='1-3;4-6' 按自定义分段（分号隔开）。"""
    import pypdfium2 as pdfium
    src = _open(pdf, password)
    n = len(src)
    stem = os.path.splitext(os.path.basename(pdf))[0]
    outdir = outdir or os.path.join(os.path.dirname(os.path.abspath(pdf)), stem + '_split')
    os.makedirs(outdir, exist_ok=True)
    if ranges:
        groups = [parse_pages(r, n) for r in ranges.split(';') if r.strip()]
    else:
        every = max(1, int(every))
        groups = [list(range(i, min(i + every, n))) for i in range(0, n, every)]
    outs = []
    for g in groups:
        if not g:
            continue
        label = '%d' % (g[0] + 1) if len(g) == 1 else '%d-%d' % (g[0] + 1, g[-1] + 1)
        path = os.path.join(outdir, '%s-p%s.pdf' % (stem, label))
        out = pdfium.PdfDocument.new()
        out.import_pages(src, pages=g)
        _save(out, path)
        outs.append(path)
    return {'outputs': outs, 'count': len(outs)}


def rotate(pdf, output, angle=90, pages=None, password=None):
    """顺时针旋转指定页（默认全部），angle 取 90/180/270/-90。"""
    angle = int(angle) % 360
    if angle not in (0, 90, 180, 270):
        raise ValueError('旋转角度必须是 90 的倍数')
    doc = _open(pdf, password)
    idx = parse_pages(pages, len(doc))
    for i in idx:
        page = doc[i]
        page.set_rotation((page.get_rotation() + angle) % 360)
    _save(doc, output)
    return {'output': output, 'rotated_pages': len(idx)}


def extract_text(pdf, output=None, pages=None, password=None):
    """提取文字层（扫描件没有文字层会得到空文本）。output 为空时返回字符串。"""
    doc = _open(pdf, password)
    idx = parse_pages(pages, len(doc))
    parts = []
    for i in idx:
        txt = doc[i].get_textpage().get_text_range().replace('\r\n', '\n').replace('\r', '\n')
        parts.append(txt.rstrip() + '\n')
    text = '\f'.join(parts)  # 换页符分隔各页
    if output:
        with open(output, 'w', encoding='utf-8') as f:
            f.write(text)
        return {'output': output, 'pages': len(idx), 'chars': len(text)}
    return text


def _save(doc, path):
    """先写临时文件再替换，输出路径与输入相同（原地旋转）时也安全。"""
    path = os.path.abspath(path)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + '.pdf2word-tmp'
    doc.save(tmp)
    doc.close()
    os.replace(tmp, path)
