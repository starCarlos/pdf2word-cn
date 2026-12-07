# -*- coding: utf-8 -*-
"""常见格式互转：PDF → 图片、图片 → PDF、Office 文档 → PDF。"""
import os
import re
import tempfile

IMAGE_EXTS = ('.png', '.jpg', '.jpeg', '.tif', '.tiff', '.bmp', '.gif', '.webp', '.heic')
OFFICE_EXTS = ('.doc', '.docx', '.odt', '.rtf', '.wps', '.xls', '.xlsx', '.ods', '.csv', '.ppt', '.pptx',
               '.odp', '.txt', '.html', '.htm')


def parse_pages(spec, n):
    """'1-3,5' → [0,1,2,4]（0 起）；空表示全部。"""
    if not spec:
        return list(range(n))
    out = []
    for part in str(spec).split(','):
        part = part.strip()
        if not part:
            continue
        if '-' in part:
            a, b = part.split('-', 1)
            a = int(a) if a else 1
            b = int(b) if b else n
            out.extend(range(a - 1, min(b, n)))
        else:
            out.append(int(part) - 1)
    return [i for i in out if 0 <= i < n]


def pdf_to_images(pdf, outdir=None, dpi=150, fmt='png', pages=None, quality=90):
    """PDF 每页导出为图片，返回文件路径列表。"""
    import pypdfium2 as pdfium
    fmt = fmt.lower().replace('jpeg', 'jpg')
    if fmt not in ('png', 'jpg', 'webp', 'tiff'):
        raise ValueError('不支持的图片格式：%s' % fmt)
    stem = os.path.splitext(os.path.basename(pdf))[0]
    outdir = outdir or os.path.join(os.path.dirname(os.path.abspath(pdf)), stem + '_pages')
    os.makedirs(outdir, exist_ok=True)
    doc = pdfium.PdfDocument(pdf)
    idx = parse_pages(pages, len(doc))
    width = max(2, len(str(len(doc))))
    outs = []
    for i in idx:
        img = doc[i].render(scale=dpi / 72.0).to_pil()
        path = os.path.join(outdir, '%s-p%0*d.%s' % (stem, width, i + 1, fmt))
        if fmt == 'jpg':
            img.convert('RGB').save(path, quality=quality)
        elif fmt == 'webp':
            img.save(path, quality=quality)
        else:
            img.save(path)
        outs.append(path)
    return outs


def _natural_key(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', s)]


def collect_images(inputs):
    files = []
    for p in inputs:
        if os.path.isdir(p):
            files += sorted((os.path.join(p, f) for f in os.listdir(p) if f.lower().endswith(IMAGE_EXTS)),
                            key=_natural_key)
        else:
            files.append(p)
    if not files:
        raise ValueError('没有找到图片')
    return files


def images_to_pdf(inputs, output, page_size=None, margin_mm=0.0):
    """多张图片（或一个目录）合成一个 PDF。JPEG 无损嵌入；page_size='A4' 时等比放进 A4 页面。"""
    import img2pdf
    from PIL import Image
    files = collect_images(inputs)
    tmpd = tempfile.mkdtemp(prefix='pdf2word_img2pdf_')
    try:
        ready = []
        for i, f in enumerate(files):
            ext = os.path.splitext(f)[1].lower()
            if ext in ('.jpg', '.jpeg'):
                ready.append(f)
                continue
            im = Image.open(f)
            # img2pdf 不接受带透明通道的图，HEIC/WebP 等也先转成 PNG
            if im.mode in ('RGBA', 'LA', 'P') or ext not in ('.png', '.tif', '.tiff'):
                if im.mode in ('RGBA', 'LA', 'P'):
                    im = im.convert('RGBA')
                    bg = Image.new('RGB', im.size, (255, 255, 255))
                    bg.paste(im, mask=im.split()[-1])
                    im = bg
                else:
                    im = im.convert('RGB')
                p = os.path.join(tmpd, '%04d.png' % i)
                im.save(p)
                ready.append(p)
            else:
                ready.append(f)
        layout = None
        if page_size:
            sizes = {'A4': (210, 297), 'A3': (297, 420), 'A5': (148, 210), 'LETTER': (215.9, 279.4)}
            w, h = sizes[page_size.upper()]
            m = img2pdf.mm_to_pt(margin_mm)
            layout = img2pdf.get_layout_fun((img2pdf.mm_to_pt(w), img2pdf.mm_to_pt(h)),
                                            border=(m, m) if margin_mm else None,
                                            fit=img2pdf.FitMode.into, auto_orient=True)
        data = img2pdf.convert(ready, layout_fun=layout) if layout else img2pdf.convert(ready)
        os.makedirs(os.path.dirname(os.path.abspath(output)), exist_ok=True)
        with open(output, 'wb') as fh:
            fh.write(data)
        return output
    finally:
        import shutil
        shutil.rmtree(tmpd, ignore_errors=True)


def office_to_pdf(inputs, outdir=None):
    """Word/Excel/PPT/ODF 等转 PDF（调用 LibreOffice），返回输出路径列表。"""
    from .office import soffice_convert
    groups = {}
    for f in inputs:
        d = outdir or os.path.dirname(os.path.abspath(f))
        groups.setdefault(d, []).append(f)
    outs = []
    for d, files in groups.items():
        outs += soffice_convert(files, d, 'pdf')
    return outs
