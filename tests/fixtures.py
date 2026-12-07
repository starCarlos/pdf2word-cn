# -*- coding: utf-8 -*-
"""用 reportlab 生成合成测试 PDF（内容为虚构，模拟 Word 导出的中文学习单的各种版式元素）。"""
from reportlab.lib.colors import black, red
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen import canvas

W, H = 595.3, 841.9
LEFT, RIGHT = 90.0, 504.0
FONT = 'STSong-Light'
pdfmetrics.registerFont(UnicodeCIDFont(FONT))

HEADER = '合作学习：在小组中学会思考、学会表达！'
TITLE = '“分数的初步认识”学习单'
PARA = ('同学们，生活中我们经常需要把一个物体平均分成几份，比如把一块蛋糕平均分给四个小朋友，'
        '每人得到的就是这块蛋糕的四分之一。今天我们一起来认识分数，看看分数在生活中还有哪些用处，'
        '并试着用自己的话说一说分数表示的意思。')
EMPH_LINE = ('（1）把一张纸平均分成8份，', '每份是它的几分之一', '？请你写一写。')
BOLD_LINE = ('2.小明说：“', '分母越大', '，每一份就越小。”你同意吗？')
RED_LINE = ('3.请你和同桌交流。', '（教师提示：先折一折，再涂一涂）')
TABLE = [('图形', '平均分成', '每份是'), ('长方形', '4份', '四分之一'), ('圆形', '3份', '三分之一')]
PAGE2 = '4.对于今天的学习内容，你还能提出什么问题？'
FOOTERS = ('— 1 —', '— 2 —')


def _y(top, size):
    """把"字顶距页面上边的距离"换算成 reportlab 的基线 y（宋体：字身框顶 ≈ 基线 + 0.88em）。"""
    return H - top - 0.88 * size


def _text(c, x, top, s, size=12, mode=0, color=black):
    c.saveState()  # 渲染模式（Tr）属于图形状态，不隔离会泄漏到后面的文字
    t = c.beginText(x, _y(top, size))
    t.setFont(FONT, size)
    t.setFillColor(color)
    if mode in (1, 2):
        c.setLineWidth(0.3)
        t.setStrokeColor(color)
    t.setTextRenderMode(mode)
    t.textOut(s)
    c.drawText(t)
    c.restoreState()
    return x + c.stringWidth(s, FONT, size)


def _header_footer(c, page):
    _text(c, LEFT, 44, HEADER, 9)
    c.setLineWidth(0.6)
    c.line(LEFT, H - 56, RIGHT, H - 56)
    w = c.stringWidth(FOOTERS[page], FONT, 9)
    _text(c, (LEFT + RIGHT - w) / 2, 790, FOOTERS[page], 9)


def make_worksheet(path):
    c = canvas.Canvas(str(path), pagesize=(W, H))
    # ---------- 第 1 页
    _header_footer(c, 0)
    tw = c.stringWidth(TITLE, FONT, 16)
    _text(c, (LEFT + RIGHT - tw) / 2, 80, TITLE, 16)
    # 班级＿＿ 姓名＿＿（下划线是细横线）
    x = _text(c, 190, 110, '班级')
    c.setLineWidth(0.6)
    c.line(x, H - 122.5, x + 48, H - 122.5)
    x = _text(c, x + 60, 110, '姓名')
    c.line(x, H - 122.5, x + 72, H - 122.5)
    _text(c, LEFT, 145, '【我的目标】', 12)
    # 首行缩进两字、按 34 字折行的段落
    per = 34
    lines = [PARA[:per - 2]]
    rest = PARA[per - 2:]
    while rest:
        lines.append(rest[:per])
        rest = rest[per:]
    top = 165
    for i, ln in enumerate(lines):
        _text(c, LEFT + (24 if i == 0 else 0), top, ln)
        top += 19.5
    # 着重号：字下方单独一行的"．"，与 Word 导出的位置关系一致
    top += 19.5
    x0 = _text(c, LEFT, top, EMPH_LINE[0])
    x1 = _text(c, x0, top, EMPH_LINE[1])
    _text(c, x1, top, EMPH_LINE[2])
    n = len(EMPH_LINE[1])
    for k in range(n):
        _text(c, x0 + 12 * k + 9.5, top + 4.6, '．')
    top += 39
    # 描边伪粗体
    x = _text(c, LEFT, top, BOLD_LINE[0])
    x = _text(c, x, top, BOLD_LINE[1], mode=2)
    _text(c, x, top, BOLD_LINE[2])
    top += 39
    # 红色批注
    x = _text(c, LEFT, top, RED_LINE[0])
    _text(c, x, top, RED_LINE[1], color=red)
    top += 30
    # 3×3 表格
    colw, rowh = [80, 90, 90], 22
    c.setLineWidth(0.5)
    y = top
    for r, row in enumerate(TABLE):
        x = LEFT
        for ci, cell in enumerate(row):
            c.rect(x, H - y - rowh, colw[ci], rowh, stroke=1, fill=0)
            cw = c.stringWidth(cell, FONT, 10.5)
            _text(c, x + (colw[ci] - cw) / 2, y + 5.5, cell, 10.5)
            x += colw[ci]
        y += rowh
    top = y + 30
    # 行尾下划线填空
    x = _text(c, LEFT, top, '（2）四分之一写作：')
    c.line(x, H - top - 12.5, x + 150, H - top - 12.5)
    c.showPage()
    # ---------- 第 2 页
    _header_footer(c, 1)
    _text(c, LEFT, 80, PAGE2)
    c.showPage()
    c.save()
    return path


def make_images(dirpath, n=3):
    """生成几张测试图片（含一张带透明通道的 PNG 和一张 JPEG）。"""
    from PIL import Image, ImageDraw
    paths = []
    for i in range(n):
        mode = 'RGBA' if i == 0 else 'RGB'
        im = Image.new(mode, (400 + 50 * i, 300), (255, 255, 255, 0) if mode == 'RGBA' else (240, 240, 240))
        ImageDraw.Draw(im).rectangle((20, 20, 200, 150), outline=(200, 0, 0), width=4)
        ext = 'jpg' if i == n - 1 else 'png'
        p = dirpath / ('img%d.%s' % (i + 1, ext))
        (im.convert('RGB') if ext == 'jpg' else im).save(p)
        paths.append(p)
    return paths
