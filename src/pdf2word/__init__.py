# -*- coding: utf-8 -*-
"""pdf2word：PDF 转可编辑 Word（保留中文版式），附带 PDF/图片/Office 互转与常用 PDF 页面操作。

    >>> from pdf2word import pdf_to_docx, merge
    >>> report = pdf_to_docx('讲义.pdf', '讲义.docx')
    >>> merge(['a.pdf', 'b.pdf:1-3'], 'all.pdf')
"""
__version__ = '0.1.0'

_LAZY = {
    'pdf_to_docx': 'engine', 'inspect_pdf': 'engine',
    'check': 'office',
    'pdf_to_images': 'convert', 'images_to_pdf': 'convert', 'office_to_pdf': 'convert',
    'merge': 'pdfops', 'split': 'pdfops', 'extract': 'pdfops', 'rotate': 'pdfops', 'extract_text': 'pdfops',
}

__all__ = ['__version__'] + list(_LAZY)


def __getattr__(name):  # 延迟导入，`pdf2word --version` 不必加载重依赖
    mod = _LAZY.get(name)
    if mod is None:
        raise AttributeError(name)
    import importlib
    return getattr(importlib.import_module('.' + mod, __name__), name)
