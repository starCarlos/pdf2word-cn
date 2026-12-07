# -*- coding: utf-8 -*-
"""LibreOffice 相关：查找 soffice、Office 文档转 PDF、docx 与原 PDF 渲染比对。"""
import difflib
import glob
import os
import re
import shutil
import subprocess
import sys
import tempfile

CACHE = os.path.join(os.path.expanduser('~'), '.cache', 'pdf2word')

# macOS 上的 LibreOffice 默认找不到系统字体，需要指定 fontconfig；同时把 Windows 中文字体名映射到 macOS 自带字体
_MAC_FONTS_CONF = '''<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "fonts.dtd">
<fontconfig>
  <dir>/System/Library/Fonts</dir>
  <dir>/System/Library/Fonts/Supplemental</dir>
  <dir>/Library/Fonts</dir>
  <dir>~/Library/Fonts</dir>
  <dir>/System/Library/AssetsV2</dir>
  <cachedir>%s</cachedir>
  <alias><family>宋体</family><prefer><family>Songti SC</family><family>STSong</family></prefer></alias>
  <alias><family>SimSun</family><prefer><family>Songti SC</family><family>STSong</family></prefer></alias>
  <alias><family>黑体</family><prefer><family>Heiti SC</family><family>STHeiti</family><family>PingFang SC</family></prefer></alias>
  <alias><family>SimHei</family><prefer><family>Heiti SC</family><family>STHeiti</family><family>PingFang SC</family></prefer></alias>
  <alias><family>楷体</family><prefer><family>Kaiti SC</family><family>STKaiti</family><family>Songti SC</family></prefer></alias>
  <alias><family>仿宋</family><prefer><family>STFangsong</family><family>Songti SC</family></prefer></alias>
  <alias><family>微软雅黑</family><prefer><family>PingFang SC</family></prefer></alias>
</fontconfig>
'''


def find_soffice():
    """按常见安装位置查找 LibreOffice 的 soffice，可用环境变量 PDF2WORD_SOFFICE 指定。"""
    env = os.environ.get('PDF2WORD_SOFFICE')
    if env and os.path.exists(env):
        return env
    cands = [
        os.path.expanduser('~/Applications/LibreOffice.app/Contents/MacOS/soffice'),
        '/Applications/LibreOffice.app/Contents/MacOS/soffice',
        '/usr/bin/soffice', '/usr/local/bin/soffice', '/usr/lib/libreoffice/program/soffice',
        '/opt/libreoffice/program/soffice', '/snap/bin/libreoffice',
    ]
    for pf in (os.environ.get('ProgramFiles'), os.environ.get('ProgramFiles(x86)')):
        if pf:
            cands.append(os.path.join(pf, 'LibreOffice', 'program', 'soffice.exe'))
    cands += glob.glob('/opt/libreoffice*/program/soffice')
    for p in cands:
        if os.path.exists(p):
            return p
    return shutil.which('soffice') or shutil.which('libreoffice')


class SofficeNotFound(RuntimeError):
    pass


def _env():
    env = dict(os.environ)
    if sys.platform == 'darwin' and 'FONTCONFIG_FILE' not in env:
        os.makedirs(CACHE, exist_ok=True)
        conf = os.path.join(CACHE, 'fonts.conf')
        with open(conf, 'w', encoding='utf-8') as f:
            f.write(_MAC_FONTS_CONF % os.path.join(CACHE, 'fccache'))
        env['FONTCONFIG_FILE'] = conf
    return env


def soffice_convert(inputs, outdir, fmt='pdf', timeout=600):
    """用 LibreOffice 批量转换，返回输出文件路径列表（与 inputs 一一对应）。

    文件名含中文引号等字符时 soffice 偶尔出错，所以先拷成 ASCII 临时名再转。
    """
    so = find_soffice()
    if not so:
        raise SofficeNotFound('没找到 LibreOffice（soffice）。请安装 LibreOffice，或用环境变量 PDF2WORD_SOFFICE 指定路径')
    os.makedirs(outdir, exist_ok=True)
    tmpd = tempfile.mkdtemp(prefix='pdf2word_so_')
    try:
        staged = []
        for i, src in enumerate(inputs):
            ext = os.path.splitext(src)[1].lower() or '.bin'
            dst = os.path.join(tmpd, 'f%03d%s' % (i, ext))
            shutil.copy(src, dst)
            staged.append(dst)
        profile = 'file://' + os.path.join(CACHE, 'lo_profile').replace('\\', '/')
        if os.name == 'nt':
            profile = 'file:///' + os.path.join(CACHE, 'lo_profile').replace('\\', '/')
        cmd = [so, '-env:UserInstallation=' + profile, '--headless', '--convert-to', fmt, '--outdir', tmpd] + staged
        subprocess.run(cmd, env=_env(), check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                       timeout=timeout)
        outs = []
        ext = '.' + fmt.split(':')[0]
        for src, st in zip(inputs, staged):
            produced = os.path.splitext(st)[0] + ext
            if not os.path.exists(produced):
                raise RuntimeError('LibreOffice 没能转换：%s' % src)
            target = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + ext)
            shutil.move(produced, target)
            outs.append(target)
        return outs
    finally:
        shutil.rmtree(tmpd, ignore_errors=True)


def _pdf_text(path):
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(path)
    parts = []
    for i in range(len(doc)):
        parts.append(doc[i].get_textpage().get_text_range())
    # 着重号在 PDF 里常以"．"字符出现，比对时与空白一起去掉
    return len(doc), re.sub('[\\s．]+', '', ''.join(parts))


def check(pdf, docx, outdir=None, zoom=1.0):
    """把 docx 用 LibreOffice 渲染回 PDF，与原 PDF 比页数、文字，并逐页输出左右并排对比图。"""
    import pypdfium2 as pdfium
    from PIL import Image
    stem = os.path.splitext(os.path.basename(docx))[0]
    outdir = outdir or os.path.join(CACHE, 'check', stem)
    if os.path.isdir(outdir):
        shutil.rmtree(outdir)
    os.makedirs(outdir)
    rendered = soffice_convert([docx], outdir, 'pdf')[0]
    os.replace(rendered, os.path.join(outdir, 'rendered.pdf'))
    rendered = os.path.join(outdir, 'rendered.pdf')
    a, b = pdfium.PdfDocument(pdf), pdfium.PdfDocument(rendered)
    imgs = []
    for i in range(max(len(a), len(b))):
        cols = []
        for d in (a, b):
            if i < len(d):
                cols.append(d[i].render(scale=zoom).to_pil().convert('RGB'))
            else:
                cols.append(Image.new('RGB', (int(595 * zoom), int(842 * zoom)), (200, 200, 200)))
        canvas = Image.new('RGB', (cols[0].width + cols[1].width + 12, max(c.height for c in cols)), (220, 40, 40))
        canvas.paste(cols[0], (0, 0))
        canvas.paste(cols[1], (cols[0].width + 12, 0))
        p = os.path.join(outdir, 'compare-p%d.png' % (i + 1))
        canvas.save(p)
        imgs.append(p)
    na, ta = _pdf_text(pdf)
    nb, tb = _pdf_text(rendered)
    sm = difflib.SequenceMatcher(None, ta, tb, autojunk=False)
    diffs = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op != 'equal':
            diffs.append('%s 原:%r 新:%r' % (op, ta[max(0, i1 - 6):i2 + 6][:60], tb[max(0, j1 - 6):j2 + 6][:60]))
    return {'original_pages': na, 'docx_pages': nb, 'text_similarity': round(sm.ratio(), 4),
            'chars_original': len(ta), 'chars_docx': len(tb), 'diffs': diffs[:15],
            'compare_images': imgs, 'rendered_pdf': rendered,
            'note': '左=原 PDF，右=docx 经 LibreOffice 渲染。LibreOffice 不画字下着重号、不让句末标点溢出边界，'
                    '个别行可能比 Word 多折一行'}
