# -*- coding: utf-8 -*-
"""命令行入口：pdf2word <子命令> ...；第一个参数是文件时默认执行 docx。"""
import argparse
import json
import os
import sys

from . import __version__

COMMANDS = ('docx', 'auto', 'inspect', 'check', 'pdf2img', 'img2pdf', 'office2pdf', 'word2pdf',
            'merge', 'split', 'extract', 'rotate', 'text')


def _print(obj):
    print(json.dumps(obj, ensure_ascii=False, indent=1))


def build_parser():
    ap = argparse.ArgumentParser(
        prog='pdf2word',
        description='PDF 转可编辑 Word（保留中文版式），以及 PDF/图片/Office 常见格式互转',
        epilog='示例：pdf2word 讲义.pdf --check | pdf2word pdf2img a.pdf --dpi 200 | '
               'pdf2word img2pdf 扫描/ -o 合集.pdf --page-size A4 | pdf2word office2pdf 报告.docx')
    ap.add_argument('-V', '--version', action='version', version='pdf2word ' + __version__)
    sub = ap.add_subparsers(dest='cmd')

    p = sub.add_parser('docx', aliases=['auto'], help='PDF → 可编辑 docx（默认子命令）')
    p.add_argument('pdf')
    p.add_argument('-o', '--output', help='输出 docx 路径（默认与 PDF 同目录，不覆盖已有文件）')
    p.add_argument('--no-page-breaks', action='store_true', help='不在原 PDF 分页处强制分页')
    p.add_argument('--check', action='store_true', help='转换后用 LibreOffice 渲染比对')

    p = sub.add_parser('inspect', help='导出页面截图和结构清单（手工精修用）')
    p.add_argument('pdf')
    p.add_argument('-d', '--outdir')

    p = sub.add_parser('check', help='把 docx 渲染回 PDF，与原件比页数/文字并输出对比图')
    p.add_argument('pdf')
    p.add_argument('docx')
    p.add_argument('-d', '--outdir')
    p.add_argument('--zoom', type=float, default=1.0)

    p = sub.add_parser('pdf2img', help='PDF 每页导出图片')
    p.add_argument('pdf')
    p.add_argument('-d', '--outdir', help='默认 <PDF 名>_pages/')
    p.add_argument('--dpi', type=int, default=150)
    p.add_argument('-f', '--format', default='png', choices=['png', 'jpg', 'webp', 'tiff'])
    p.add_argument('-p', '--pages', help="页码范围，如 '1-3,5'（默认全部）")

    p = sub.add_parser('img2pdf', help='图片（多张或一个目录）合成 PDF')
    p.add_argument('images', nargs='+')
    p.add_argument('-o', '--output', required=True)
    p.add_argument('--page-size', choices=['A4', 'A3', 'A5', 'Letter'], help='放进固定纸张（默认页面=图片尺寸）')
    p.add_argument('--margin', type=float, default=0.0, help='配合 --page-size 的页边距（毫米）')

    p = sub.add_parser('office2pdf', aliases=['word2pdf'], help='Word/Excel/PPT 等转 PDF（需要 LibreOffice）')
    p.add_argument('files', nargs='+')
    p.add_argument('-d', '--outdir', help='默认与源文件同目录')

    p = sub.add_parser('merge', help="合并 PDF，可写 a.pdf:1-3 只取部分页")
    p.add_argument('pdfs', nargs='+')
    p.add_argument('-o', '--output', required=True)
    p.add_argument('--password')

    p = sub.add_parser('split', help='拆分 PDF：默认每页一个文件')
    p.add_argument('pdf')
    p.add_argument('-d', '--outdir', help='默认 <PDF 名>_split/')
    p.add_argument('-n', '--every', type=int, default=1, help='每 N 页一个文件')
    p.add_argument('-r', '--ranges', help="自定义分段，分号隔开，如 '1-3;4-6;7-'")
    p.add_argument('--password')

    p = sub.add_parser('extract', help='把指定页另存为新 PDF')
    p.add_argument('pdf')
    p.add_argument('pages', help="如 '2-4,7'")
    p.add_argument('-o', '--output', required=True)
    p.add_argument('--password')

    p = sub.add_parser('rotate', help='旋转页面（顺时针）')
    p.add_argument('pdf')
    p.add_argument('-a', '--angle', type=int, default=90, choices=[90, 180, 270, -90])
    p.add_argument('-p', '--pages', help='默认全部')
    p.add_argument('-o', '--output', help='默认覆盖原文件')
    p.add_argument('--password')

    p = sub.add_parser('text', help='提取 PDF 文字层')
    p.add_argument('pdf')
    p.add_argument('-o', '--output', help='默认打印到屏幕')
    p.add_argument('-p', '--pages')
    p.add_argument('--password')
    return ap


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv and argv[0] not in COMMANDS and not argv[0].startswith('-'):
        argv.insert(0, 'docx')
    ap = build_parser()
    args = ap.parse_args(argv)
    if not args.cmd:
        ap.print_help()
        return 1
    try:
        return _run(args)
    except Exception as e:  # noqa  命令行里给出可读错误
        if os.environ.get('PDF2WORD_DEBUG'):
            raise
        print('pdf2word: %s: %s' % (type(e).__name__, e), file=sys.stderr)
        return 2


def _run(args):
    from . import engine, office, convert
    cache = office.CACHE
    if args.cmd in ('docx', 'auto'):
        rep = engine.pdf_to_docx(args.pdf, args.output, page_breaks=not args.no_page_breaks)
        _print(rep)
        if args.check:
            _print(office.check(args.pdf, rep['output']))
    elif args.cmd == 'inspect':
        outdir = args.outdir or os.path.join(cache, 'inspect', os.path.splitext(os.path.basename(args.pdf))[0])
        _print(engine.inspect_pdf(args.pdf, outdir))
    elif args.cmd == 'check':
        _print(office.check(args.pdf, args.docx, args.outdir, args.zoom))
    elif args.cmd == 'pdf2img':
        outs = convert.pdf_to_images(args.pdf, args.outdir, args.dpi, args.format, args.pages)
        _print({'images': outs, 'count': len(outs)})
    elif args.cmd == 'img2pdf':
        out = convert.images_to_pdf(args.images, args.output, args.page_size, args.margin)
        _print({'output': out})
    elif args.cmd in ('office2pdf', 'word2pdf'):
        _print({'outputs': convert.office_to_pdf(args.files, args.outdir)})
    elif args.cmd in ('merge', 'split', 'extract', 'rotate', 'text'):
        from . import pdfops
        if args.cmd == 'merge':
            _print(pdfops.merge(args.pdfs, args.output, args.password))
        elif args.cmd == 'split':
            _print(pdfops.split(args.pdf, args.outdir, args.every, args.ranges, args.password))
        elif args.cmd == 'extract':
            _print(pdfops.extract(args.pdf, args.output, args.pages, args.password))
        elif args.cmd == 'rotate':
            _print(pdfops.rotate(args.pdf, args.output or args.pdf, args.angle, args.pages, args.password))
        else:
            res = pdfops.extract_text(args.pdf, args.output, args.pages, args.password)
            if isinstance(res, dict):
                _print(res)
            else:
                sys.stdout.write(res)
    return 0


if __name__ == '__main__':
    sys.exit(main())
