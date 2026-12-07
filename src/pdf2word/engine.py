# -*- coding: utf-8 -*-
"""识别与重排引擎：读取 PDF 中每个字的位置/字体/颜色，重建为可编辑的 docx。

面向由 Word/WPS 导出的文字型 PDF（讲义、学习单、实录、公文等），保留：
字体字号、颜色、粗体（含描边伪粗体）、着重号、下划线填空、表格、页眉页脚、答题空白和原分页。
"""
import collections
import os
import re
import shutil
import statistics
import tempfile

DOT_CHARS = set('\uff0e\u00b7\u2022\u30fb')          # ．·•・
SPACE_CHARS = set(' \u3000\xa0\t')


# ============================================================ 通用小工具
def default_out(pdf, suffix='.docx'):
    """默认与 PDF 同目录同名；PDF 在微信/系统临时目录里时改为输出到当前目录。"""
    src = os.path.abspath(pdf)
    stem = os.path.splitext(os.path.basename(src))[0]
    temp_like = ('/Library/Containers/', '/var/folders/', '/private/var/', '/tmp/', '/private/tmp/',
                 os.sep + 'Temp' + os.sep)  # 微信/系统临时目录
    folder = os.getcwd() if any(t in src for t in temp_like) else os.path.dirname(src)
    out = os.path.join(folder, stem + suffix)
    k = 1
    while os.path.exists(out):  # 不覆盖已有文件
        out = os.path.join(folder, '%s-pdf2word%s%s' % (stem, '' if k == 1 else '-%d' % k, suffix))
        k += 1
    return out


def font_family(fontname):
    name = re.sub(r'^[A-Z]{6}\+', '', fontname or '')
    low = name.lower()
    table = [
        (('simhei', 'heiti', '黑体', 'hei'), '黑体'),
        (('kaiti', 'stkaiti', '楷'), '楷体'),
        (('fangsong', 'stfangsong', '仿宋'), '仿宋'),
        (('yahei', '雅黑'), '微软雅黑'),
        (('simsun', 'nsimsun', 'songti', 'stsong', 'song', '宋'), '宋体'),
        (('timesnewroman', 'times'), 'Times New Roman'),
        (('arial', 'helvetica'), 'Arial'),
        (('calibri',), 'Calibri'),
        (('cambria',), 'Cambria'),
        (('symbol',), 'Symbol'),
    ]
    for keys, fam in table:
        if any(k in low.replace(' ', '').replace('-', '') for k in keys):
            return fam
    return '宋体'


def font_flags(fontname):
    low = (fontname or '').lower()
    bold = any(k in low for k in ('bold', ',bd', '-bd', 'black', 'heavy', 'semibold', 'demi'))
    italic = any(k in low for k in ('italic', 'oblique'))
    return bold, italic


def to_rgb(col):
    """pdfplumber 的 non_stroking_color → (r,g,b) 0-255；接近黑色返回 None。"""
    if col is None:
        return None
    if isinstance(col, (int, float)):
        col = (col,)
    try:
        col = tuple(float(v) for v in col)
    except (TypeError, ValueError):
        return None
    if len(col) == 1:
        r = g = b = col[0]
    elif len(col) == 3:
        r, g, b = col
    elif len(col) == 4:
        c, m, y, k = col
        r, g, b = (1 - c) * (1 - k), (1 - m) * (1 - k), (1 - y) * (1 - k)
    else:
        return None
    if max(r, g, b) <= 0.3 and max(r, g, b) - min(r, g, b) < 0.15:
        return None
    return (int(round(r * 255)), int(round(g * 255)), int(round(b * 255)))


def overlap(a, b, pad=0.0):
    """a,b = (x0, top, x1, bottom)"""
    return not (a[2] + pad < b[0] or b[2] + pad < a[0] or a[3] + pad < b[1] or b[3] + pad < a[1])


def inside(c, box, tol=1.0):
    cx = (c['x0'] + c['x1']) / 2
    cy = (c['top'] + c['bottom']) / 2
    return box[0] - tol <= cx <= box[2] + tol and box[1] - tol <= cy <= box[3] + tol


def mode(values, default=None):
    if not values:
        return default
    return collections.Counter(values).most_common(1)[0][0]


# ============================================================ 分析
class Line(object):
    __slots__ = ('page', 'chars', 'x0', 'x1', 'top', 'bottom', 'size', 'role')

    def __init__(self, page, chars):
        self.page = page
        self.chars = sorted(chars, key=lambda c: c['x0'])
        self.refresh()
        self.role = 'body'

    def refresh(self):
        vis = [c for c in self.chars if c['text'] not in SPACE_CHARS or c.get('underline')] or self.chars
        self.x0 = min(c['x0'] for c in vis)
        self.x1 = max(c['x1'] for c in vis)
        self.top = min(c['top'] for c in vis)
        self.bottom = max(c['bottom'] for c in vis)
        self.size = mode([round(c['size'] * 2) / 2 for c in vis], 12)

    @property
    def text(self):
        return ''.join(c['text'] for c in self.chars)

    @property
    def visible(self):
        return [c for c in self.chars if c['text'] not in SPACE_CHARS or c.get('underline')]

    def bbox(self):
        return (self.x0, self.top, self.x1, self.bottom)


def group_lines(page_no, chars):
    """按 top 聚类成行（容差 0.25 字号），行内按 x 排序。"""
    chars = sorted(chars, key=lambda c: (c['top'], c['x0']))
    rows = []
    for c in chars:
        tol = max(1.5, 0.25 * c['size'])
        placed = False
        for row in reversed(rows[-4:]):
            if abs(row['top'] - c['top']) <= tol:
                row['chars'].append(c)
                placed = True
                break
        if not placed:
            rows.append({'top': c['top'], 'chars': [c]})
    lines = [Line(page_no, r['chars']) for r in rows]
    # 同一行里如果被大段空白隔开且属于左右两栏，仍视为一行（worksheet 常见），这里不拆
    return [ln for ln in lines if ln.text.strip() or any(c.get('underline') for c in ln.chars)]


def dedupe(chars):
    """去掉叠印重复字符（伪粗体），并把被叠印的字标记为粗体。"""
    seen = {}
    out = []
    for c in chars:
        key = (c['text'], round(c['x0']), round(c['top']))
        if key in seen:
            seen[key]['fake_bold'] = True
            continue
        c = dict(c)
        seen[key] = c
        out.append(c)
    return out


def analyze(pdf_path, img_dir=None):
    """返回文档模型：pages=[{width,height,blocks:[...]}], header/footer 信息与统计。"""
    import pdfplumber
    import pypdfium2 as pdfium

    img_dir = img_dir or tempfile.mkdtemp(prefix='pdf2word_img_')
    os.makedirs(img_dir, exist_ok=True)
    fdoc = _Renderer(pdfium.PdfDocument(pdf_path))
    model = {'pages': [], 'warnings': [], 'img_dir': img_dir}

    with pdfplumber.open(pdf_path) as pdf:
        for pno, pg in enumerate(pdf.pages):
            W, H = float(pg.width), float(pg.height)
            chars = dedupe([c for c in pg.chars if c.get('upright', True) or True])
            mark_stroked_bold(fdoc.doc[pno], chars, H)
            info = {'no': pno, 'width': W, 'height': H, 'lines': [], 'tables': [], 'images': [],
                    'drawings': [], 'thin': []}

            # ---- 扫描页检测
            big_imgs = [im for im in pg.images
                        if (im['x1'] - im['x0']) * (im['bottom'] - im['top']) > 0.6 * W * H]
            if not [c for c in chars if c['text'].strip()] and big_imgs:
                model['warnings'].append('第 %d 页没有文字层（扫描件），已整页作为图片插入；要可编辑需先 OCR' % (pno + 1))
                info['images'].append({'bbox': (0, 0, W, H), 'path': crop(fdoc, pno, (0, 0, W, H), img_dir, 2.5)})
                model['pages'].append(info)
                continue

            # ---- 表格
            try:
                tables = pg.find_tables()
            except Exception as e:  # noqa
                tables = []
                model['warnings'].append('第 %d 页表格识别失败：%s' % (pno + 1, e))
            tboxes = []
            for t in tables:
                bb = tuple(float(v) for v in t.bbox)
                if (bb[2] - bb[0]) < 20 or (bb[3] - bb[1]) < 10:
                    continue
                tboxes.append(bb)
                info['tables'].append({'bbox': bb, 'cells': [tuple(float(v) for v in c) for c in t.cells if c]})

            # ---- 图片（位图）
            for im in pg.images:
                bb = (float(im['x0']), float(im['top']), float(im['x1']), float(im['bottom']))
                if (bb[2] - bb[0]) < 8 or (bb[3] - bb[1]) < 8:
                    continue
                if any(overlap(bb, t, -2) for t in tboxes):
                    continue
                bb = (max(0, bb[0]), max(0, bb[1]), min(W, bb[2]), min(H, bb[3]))
                info['images'].append({'bbox': bb})

            # ---- 矢量线段：细横线（下划线/页眉线）与矢量图（线段图等）
            segs = []
            for r in list(pg.rects) + list(pg.lines) + list(pg.curves):
                bb = (float(r['x0']), float(r['top']), float(r['x1']), float(r['bottom']))
                w, h = bb[2] - bb[0], bb[3] - bb[1]
                if w > 0.9 * W and h > 0.5 * H:
                    continue  # 背景
                if any(overlap(bb, t, 1.5) and bb[0] >= t[0] - 2 and bb[2] <= t[2] + 2 for t in tboxes):
                    continue  # 表格边框
                kind = r.get('object_type')
                if kind == 'rect' and not r.get('stroke') and not r.get('fill'):
                    continue
                if kind == 'rect' and r.get('fill') and not r.get('stroke'):
                    col = to_rgb(r.get('non_stroking_color'))
                    if h > 2.0 and col is not None and min(col) > 245:
                        continue  # 白色填充块（文本框底）
                segs.append({'bbox': bb, 'kind': kind, 'thin_h': h <= 2.0 and w > 6, 'w': w, 'h': h})
            clusters = cluster_segments(segs)
            for cl in clusters:
                if len(cl) == 1 and cl[0]['thin_h']:
                    info['thin'].append(cl[0]['bbox'])
                elif all(s['thin_h'] for s in cl) and len(cl) <= 2:
                    info['thin'].extend(s['bbox'] for s in cl)
                elif len(cl) == 1 and cl[0]['kind'] == 'rect' and cl[0]['w'] > 20 and cl[0]['h'] > 12:
                    # 单独的方框：作为 1x1 表格（答题框/文本框边框）
                    bb = cl[0]['bbox']
                    tboxes.append(bb)
                    info['tables'].append({'bbox': bb, 'cells': [bb]})
                else:
                    bb = (min(s['bbox'][0] for s in cl), min(s['bbox'][1] for s in cl),
                          max(s['bbox'][2] for s in cl), max(s['bbox'][3] for s in cl))
                    if (bb[2] - bb[0]) < 4 and (bb[3] - bb[1]) < 4:
                        continue
                    info['drawings'].append({'bbox': bb})

            # ---- 文字行（表格内的字交给表格）
            flow_chars = [c for c in chars if not any(inside(c, t) for t in tboxes)
                          and not any(inside(c, im['bbox'], 0) for im in info['images'])]
            for t in info['tables']:
                t['chars'] = [c for c in chars if inside(c, t['bbox'])]
            lines = group_lines(pno, flow_chars)

            # ---- 矢量图吸收周围的短标注文字（线段图上的数值、图例等）
            for d in info['drawings']:
                bb = d['bbox']
                for _ in range(2):
                    sz = 12
                    grow = (bb[0] - 3 * sz, bb[1] - 1.5 * sz, bb[2] + 3 * sz, bb[3] + 1.5 * sz)
                    taken = [ln for ln in lines if ln.role == 'body' and ln.x0 >= grow[0] and ln.x1 <= grow[2]
                             and ln.top >= grow[1] and ln.bottom <= grow[3] and len(ln.visible) <= 12]
                    for ln in taken:
                        ln.role = 'drawing'
                        bb = (min(bb[0], ln.x0), min(bb[1], ln.top), max(bb[2], ln.x1), max(bb[3], ln.bottom))
                d['bbox'] = (bb[0] - 2, bb[1] - 2, bb[2] + 2, bb[3] + 2)
            lines = [ln for ln in lines if ln.role != 'drawing']

            # ---- 着重号：只含"．"的行，挂到正上方那行的字上
            text_lines, dot_lines = [], []
            for ln in lines:
                vis = ln.visible
                if vis and all(c['text'] in DOT_CHARS for c in vis):
                    dot_lines.append(ln)
                else:
                    text_lines.append(ln)
            for dl in dot_lines:
                for d in dl.visible:
                    sz = d['size']
                    cands = [ln for ln in text_lines if 0.1 * sz < d['top'] - ln.top < 0.95 * sz]
                    hit = None
                    if cands:
                        ln = min(cands, key=lambda l: d['top'] - l.top)
                        ok = [c for c in ln.chars if c['x0'] - 1 <= d['x0'] <= c['x1'] + 0.5 * sz
                              and c['text'] not in SPACE_CHARS]
                        if ok:
                            hit = max(ok, key=lambda c: c['x0'])
                    if hit is not None:
                        hit['emph'] = True
                    else:  # 不是着重号，放回正文
                        text_lines.append(Line(pno, [d]))
            lines = sorted(text_lines, key=lambda l: (l.top, l.x0))
            info['lines'] = lines
            model['pages'].append(info)

    detect_header_footer(model)
    attach_underlines(model)
    layout_metrics(model)
    for info in model['pages']:
        for im in info['images']:
            if 'path' not in im:
                im['path'] = crop(fdoc, info['no'], im['bbox'], img_dir, 4)
        for d in info['drawings']:
            d['path'] = crop(fdoc, info['no'], d['bbox'], img_dir, 6)
    return model


def mark_stroked_bold(page, chars, page_height):
    """Word 导出的"加粗"常用描边渲染（render mode 1/2）而不换粗体字形，pdfplumber 看不到，用 pdfium 补。"""
    try:
        import pypdfium2.raw as raw
        boxes = []
        for obj in page.get_objects(filter=[raw.FPDF_PAGEOBJ_TEXT]):
            if raw.FPDFTextObj_GetTextRenderMode(obj.raw) in (1, 2):
                l, b, r, t = obj.get_bounds()
                boxes.append((l, page_height - t, r, page_height - b))
    except Exception:  # noqa  旧版 pdfium 没有该接口时跳过
        return
    if not boxes:
        return
    for c in chars:
        if any(inside(c, bx, 0.5) for bx in boxes):
            c['fake_bold'] = True


def cluster_segments(segs, pad=6.0):
    n = len(segs)
    parent = list(range(n))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i
    for i in range(n):
        for j in range(i + 1, n):
            a, b = segs[i], segs[j]
            if a['thin_h'] and b['thin_h']:
                continue  # 两条横线不互相合并（并排的填空线）
            if overlap(a['bbox'], b['bbox'], pad):
                parent[find(i)] = find(j)
    groups = collections.defaultdict(list)
    for i in range(n):
        groups[find(i)].append(segs[i])
    return list(groups.values())


class _Renderer(object):
    """按页缓存 pdfium 渲染结果，用于截取图片区域。"""

    def __init__(self, doc):
        self.doc = doc
        self._cache = {}

    def page_image(self, pno, scale):
        key = (pno, scale)
        if key not in self._cache:
            if len(self._cache) > 2:
                self._cache.clear()
            self._cache[key] = self.doc[pno].render(scale=scale).to_pil().convert('RGB')
        return self._cache[key]


def crop(fdoc, pno, bbox, img_dir, scale):
    img = fdoc.page_image(pno, scale)
    x0, y0, x1, y1 = [max(0, int(round(v * scale))) for v in bbox]
    x1, y1 = min(img.width, max(x1, x0 + 1)), min(img.height, max(y1, y0 + 1))
    path = os.path.join(img_dir, 'p%d_%d_%d.png' % (pno + 1, int(bbox[0]), int(bbox[1])))
    img.crop((x0, y0, x1, y1)).save(path)
    return path


def norm_hf(text):
    return re.sub(r'\d+', '#', re.sub(r'\s+', '', text))


def detect_header_footer(model):
    pages = model['pages']
    n = len(pages)
    counts = collections.Counter()
    for info in pages:
        seen = set()
        for ln in info['lines']:
            H = info['height']
            if ln.top < 0.1 * H or ln.top > 0.9 * H:
                seen.add(norm_hf(ln.text))
        counts.update(seen)
    model['header'] = None
    model['footer'] = None
    for info in pages:
        H, W = info['height'], info['width']
        for ln in info['lines']:
            key = norm_hf(ln.text)
            if not key:
                continue
            is_num = re.fullmatch(r'[-—第#页/共\s]+', key) is not None and '#' in key
            repeated = n >= 2 and counts[key] >= max(2, (n + 1) // 2)
            rule = [t for t in info['thin'] if t[2] - t[0] > 0.6 * W and 0 <= t[1] - ln.bottom <= 10]
            if ln.top < 0.1 * H and (repeated or rule or (n == 1 and ln.size < 10.5)):
                ln.role = 'header'
                if model['header'] is None:
                    model['header'] = {'line': ln, 'rule': bool(rule)}
                for t in rule:
                    info['thin'].remove(t)
            elif ln.top > 0.9 * H and (repeated or is_num):
                ln.role = 'footer'
                if model['footer'] is None:
                    model['footer'] = {'line': ln, 'page_number': is_num}
        info['lines'] = [ln for ln in info['lines'] if ln.role == 'body']


def attach_underlines(model):
    """细横线 → 下划线填空：插到所在行对应位置；没有所在行的单独成行。"""
    for info in model['pages']:
        rest = []
        for t in info['thin']:
            x0, top, x1, bottom = t
            best = None
            for ln in info['lines']:
                if ln.top + 0.4 * ln.size <= top <= ln.bottom + 4.0 and x0 < ln.x1 + 40 * ln.size and x1 > ln.x0 - 40 * ln.size:
                    if best is None or abs(top - ln.bottom) < abs(top - best.bottom):
                        best = ln
            size = best.size if best else 12
            # 横线下已有文字（被下划线的文字）就给那些字加下划线，不再插空格
            if best is not None:
                covered = [c for c in best.chars if c['x0'] >= x0 - 1 and c['x1'] <= x1 + 1 and c['text'] not in SPACE_CHARS]
                if covered and sum(c['x1'] - c['x0'] for c in covered) > 0.5 * (x1 - x0):
                    for c in covered:
                        c['u'] = True
                    continue
                # 删掉被横线覆盖的空格，换成下划线占位
                best.chars = [c for c in best.chars if not (c['text'] in SPACE_CHARS and c['x0'] >= x0 - 1 and c['x1'] <= x1 + 1)]
            pseudo = {'text': '　', 'x0': x0, 'x1': x1, 'top': (best.top if best else top - size),
                      'bottom': (best.bottom if best else top), 'size': size,
                      'fontname': '宋体', 'non_stroking_color': None, 'underline': True,
                      'n': max(1, int(round((x1 - x0) / size)))}
            if best is not None:
                best.chars.append(pseudo)
                best.chars.sort(key=lambda c: c['x0'])
                best.refresh()
            else:
                rest.append(Line(info['no'], [pseudo]))
        info['lines'] = sorted(info['lines'] + rest, key=lambda l: (l.top, l.x0))


def layout_metrics(model):
    body = [ln for info in model['pages'] for ln in info['lines']]
    sizes = [round(c['size'] * 2) / 2 for ln in body for c in ln.visible]
    model['body_size'] = mode(sizes, 12)
    long_lines = [ln for ln in body if len(ln.visible) >= 6] or body
    W = model['pages'][0]['width'] if model['pages'] else 595.3
    H = model['pages'][0]['height'] if model['pages'] else 841.9
    blocks_x0 = [ln.x0 for ln in long_lines]
    blocks_x1 = [ln.x1 for ln in long_lines]
    for info in model['pages']:
        for t in info['tables'] + info['images'] + info['drawings']:
            blocks_x0.append(t['bbox'][0])
            blocks_x1.append(t['bbox'][2])
    left = min(blocks_x0) if blocks_x0 else 72
    right = max(blocks_x1) if blocks_x1 else W - 72
    # 用"大多数长行的右端"作正文右边界，避免个别超长行把版心撑宽
    if len(long_lines) >= 5:
        xs = sorted(ln.x1 for ln in long_lines)
        right = max(xs[int(len(xs) * 0.9) - 1], right - 2 * model['body_size']) if right - xs[-1] < 1 else right
    model['left'] = left
    model['right'] = right
    # 版心上下边界
    tops, bottoms = [], []
    for info in model['pages']:
        ys = [ln.top for ln in info['lines']] + [b['bbox'][1] for b in info['tables'] + info['images'] + info['drawings']]
        ye = [ln.bottom for ln in info['lines']] + [b['bbox'][3] for b in info['tables'] + info['images'] + info['drawings']]
        if ys:
            tops.append(min(ys))
            bottoms.append(max(ye))
    model['top'] = min(tops) if tops else 72
    model['bottom'] = max(bottoms) if bottoms else H - 72
    model['page_w'], model['page_h'] = W, H

    # 各字号的常见行距（同段相邻两行 top 差）
    pitch = collections.defaultdict(list)
    for info in model['pages']:
        ls = info['lines']
        for a, b in zip(ls, ls[1:]):
            d = b.top - a.top
            if a.size == b.size and 1.0 * a.size <= d <= 2.2 * a.size:
                pitch[a.size].append(round(d * 2) / 2)
    model['pitch'] = {s: mode(v) for s, v in pitch.items()}


# ============================================================ 段落组装
START_RE = re.compile(
    r'^\s*(\d+[\.．、]|[（(]\d+[）)]|【|[一二三四五六七八九十]+[、．.]|第[一二三四五六七八九十\d]+[章节条课部分]|'
    r'[①-⑳]|[A-Za-z][\.．、]\s|[师生]\s*\d*\s*[:：]|(?:写在前面|整体反馈|总结|反思|备注|说明|附)[:：])')


def line_flags(ln, model):
    left, right, bs = model['left'], model['right'], model['body_size']
    center = (left + right) / 2
    mid = (ln.x0 + ln.x1) / 2
    width = right - left
    vis = ln.visible
    last = vis[-1] if vis else None
    full = ln.x1 >= right - 1.3 * (last['size'] if last else bs)
    centered = (not full and abs(mid - center) < max(1.0 * bs, 0.05 * width) and ln.x0 - left > 2 * bs)
    right_al = (not full and not centered and ln.x1 >= right - 1.5 * bs and ln.x0 > center)
    indented = ln.x0 - left > 0.8 * ln.size and not centered and not right_al
    return {'full': full, 'centered': centered, 'right': right_al, 'indented': indented}


def dominant_font(ln):
    vis = [c for c in ln.visible if not c.get('underline')] or ln.visible
    return mode([font_family(c.get('fontname')) for c in vis], '宋体')


def build_blocks(model, page_breaks=True):
    """把各页的行、表格、图片按纵向顺序组装成块序列。"""
    out = []
    cur = None
    for info in model['pages']:
        items = [('line', ln.top, ln) for ln in info['lines']]
        items += [('table', t['bbox'][1], t) for t in info['tables']]
        items += [('image', im['bbox'][1], im) for im in info['images']]
        items += [('image', d['bbox'][1], d) for d in info['drawings']]
        items.sort(key=lambda x: x[1])
        first_on_page = True
        for kind, _, obj in items:
            if kind != 'line':
                cur = None
                out.append({'kind': kind, 'obj': obj, 'page': info['no'],
                            'page_break': page_breaks and first_on_page and info['no'] > 0})
                first_on_page = False
                continue
            ln = obj
            fl = line_flags(ln, model)
            new = cur is None
            if not new:
                prev = cur['lines'][-1]
                pf = cur['flags'][-1]
                gap = ln.top - prev.top
                pitch = model['pitch'].get(prev.size, 1.5 * prev.size)
                if ln.page != prev.page:
                    new = not pf['full']
                    if not new and START_RE.match(ln.text):
                        new = True
                elif (fl['centered'] or pf['centered'] or fl['right'] or pf['right'] or not pf['full']
                      or fl['indented'] or START_RE.match(ln.text)
                      or abs(ln.size - prev.size) >= 1.5 or dominant_font(ln) != dominant_font(prev)
                      or gap > 1.45 * pitch + 1 or gap < 0.5 * prev.size):
                    new = True
                if not new and ln.x0 > prev.x0 + 0.8 * ln.size and len(cur['lines']) > 1:
                    new = True
            if new:
                cur = {'kind': 'para', 'lines': [], 'flags': [], 'page': ln.page,
                       'page_break': page_breaks and first_on_page and info['no'] > 0}
                out.append(cur)
            cur['lines'].append(ln)
            cur['flags'].append(fl)
            first_on_page = False
    return out


# ============================================================ 写 docx
def char_props(c, base_bold=False):
    fam = font_family(c.get('fontname'))
    bold, italic = font_flags(c.get('fontname'))
    return (fam, round(c['size'] * 2) / 2, bool(bold or c.get('fake_bold') or base_bold), italic,
            to_rgb(c.get('non_stroking_color')), bool(c.get('emph')), bool(c.get('u')))


def line_tokens(ln, model, para_left, use_tabs=True):
    """把一行的字转成 [(text, props)]，大空白转为制表符/空格；返回 tokens 和需要的 tab 位置。"""
    toks, tabs = [], []
    prev = None
    vis = [c for c in ln.chars if c['text'] not in SPACE_CHARS or c.get('underline')]
    last_vis = vis[-1] if vis else None
    skipped = 0
    for c in ln.chars:
        if c['text'] in SPACE_CHARS and not c.get('underline'):
            skipped += 1
            continue
        if prev is not None:
            gap = c['x0'] - prev['x1']
            sz = prev['size']
            if gap > 1.5 * sz and use_tabs:
                toks.append(('\t', None))
                tabs.append(c['x0'] - para_left)
            elif (skipped and gap > 0.2 * sz) or gap > 0.45 * sz:
                # 0.25em 左右的空隙是 Word"中西文自动间距"造成的，不是空格
                n = int(round(max(0.0, gap - (0.25 * sz if is_cjk_latin(prev, c) else 0)) / (0.5 * sz)))
                if n or skipped:
                    toks.append((' ' * max(1, n), char_props(prev)[:5] + (False, False)))
        skipped = 0
        if c.get('underline'):
            props = ('宋体', c['size'], False, False, None, False, True)
            if c is last_vis and use_tabs:
                # 行尾填空：用带下划线的制表符拉到横线终点（行尾空格的下划线 LibreOffice 不显示）
                toks.append(('\t', props))
                tabs.append(c['x1'] - para_left)
            else:
                toks.append(('　' * c['n'], props))
        else:
            toks.append((c['text'], char_props(c)))
        prev = c
    return toks, tabs


CJK_RE = re.compile('[\\u3400-\\u9fff\\uf900-\\ufaff]')
LATIN_RE = re.compile(r'[A-Za-z0-9]')


def is_cjk_latin(a, b):
    ta, tb = a['text'], b['text']
    return bool((CJK_RE.match(ta) and LATIN_RE.match(tb)) or (LATIN_RE.match(ta) and CJK_RE.match(tb)))


def para_autospace(lines):
    """原段落里中文与西文/数字之间是否有约 0.25em 的自动间距。"""
    on = off = 0
    for ln in lines:
        vis = [c for c in ln.chars if c['text'] not in SPACE_CHARS]
        for a, b in zip(vis, vis[1:]):
            if is_cjk_latin(a, b):
                g = b['x0'] - a['x1']
                if 0.15 * a['size'] <= g <= 0.4 * a['size']:
                    on += 1
                elif abs(g) < 0.1 * a['size']:
                    off += 1
    if on == off == 0:
        return None
    return on >= off


def set_autospace(p, on):
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    pPr = p._p.get_or_add_pPr()
    for tag in ('w:autoSpaceDE', 'w:autoSpaceDN'):
        el = OxmlElement(tag)
        el.set(qn('w:val'), '1' if on else '0')
        pPr.append(el)
    # 允许标点溢出边界（Word 中文默认行为，显式写出让 LibreOffice/WPS 也照此排版）
    for tag in ('w:kinsoku', 'w:overflowPunct'):
        el = OxmlElement(tag)
        el.set(qn('w:val'), '1')
        pPr.append(el)


def merge_tokens(toks):
    runs = []
    for text, props in toks:
        if runs and props is not None and runs[-1][1] == props:
            runs[-1][0] += text
        else:
            runs.append([text, props])
    return runs


def emit_runs(par, runs, body_font):
    from .docxkit import set_run_font, emphasize
    for text, props in runs:
        if props is None:
            r = par.add_run(text)
            continue
        fam, size, bold, italic, color, emph, under = props
        r = set_run_font(par.add_run(text), fam, size, bold, color, italic, under)
        if emph:
            emphasize(r)


def box_top(ln, L):
    return ln.top - max(0.0, (L - ln.size)) / 2.0


def para_line_spacing(block, model):
    lines = block['lines']
    maxsz = max(max(c['size'] for c in ln.visible) for ln in lines)
    diffs = [b.top - a.top for a, b in zip(lines, lines[1:]) if a.page == b.page and b.top > a.top]
    if diffs:
        L = statistics.median(diffs)
    else:
        L = model['pitch'].get(lines[0].size) or model['pitch'].get(model['body_size']) or 1.3 * lines[0].size
    return max(L, 1.05 * maxsz)


def build_docx(model, out_path, page_breaks=True):
    from . import docxkit as K
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT

    pt2cm = lambda v: v / K.PT_PER_CM  # noqa
    bs = model['body_size']
    doc = K.new_document('宋体', bs)
    W, H = model['page_w'], model['page_h']
    left, right = model['left'], model['right']
    top_m = max(18.0, model['top'] - 2)
    # 底边距：在原件最低内容之下再留不到一行的余量——Word 排版稍高时不会被挤到下一页，
    # 又不至于让跨页段落多塞一行（每页开头另有强制分页对齐）
    body_pitch = model['pitch'].get(bs) or 1.3 * bs
    blocks = build_blocks(model, page_breaks)
    # 若每个新页都以强制分页开始，多留 3 行，换个排版引擎（WPS/LibreOffice）稍微排宽也不会溢出出孤页；
    # 若有段落跨页延续，只留不到一行，保证与原件逐行对齐
    n_pages = len(model['pages'])
    forced = sum(1 for b in blocks if b.get('page_break'))
    slack = (3.0 if page_breaks and forced >= n_pages - 1 else 0.9) * body_pitch
    bot_m = max(18.0, H - model['bottom'] - slack)
    hdr = model.get('header')
    hdr_dist = pt2cm(max(10.0, hdr['line'].top - 2)) if hdr else 1.0
    K.set_page(doc, pt2cm(W), pt2cm(H), pt2cm(top_m), pt2cm(bot_m), pt2cm(left),
               pt2cm(max(18.0, W - right - 1.5)), hdr_dist, 1.0)

    if hdr:
        ln = hdr['line']
        sec = doc.sections[0]
        hp = sec.header.paragraphs[0]
        fl = line_flags(ln, model)
        hp.alignment = (WD_ALIGN_PARAGRAPH.CENTER if fl['centered'] else
                        WD_ALIGN_PARAGRAPH.RIGHT if fl['right'] else WD_ALIGN_PARAGRAPH.LEFT)
        hp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        hp.paragraph_format.line_spacing = Pt(max(ln.size * 1.3, ln.size + 2))
        toks, _ = line_tokens(ln, model, left, use_tabs=False)
        emit_runs(hp, merge_tokens(toks), '宋体')
        if hdr['rule']:
            K._bottom_border(hp, sz=8, space=1)
    else:
        hp = doc.sections[0].header.paragraphs[0]
    ftr = model.get('footer')
    if ftr and ftr['page_number']:
        K.footer_page_number(doc, size=ftr['line'].size)
    elif ftr:
        fp = doc.sections[0].footer.paragraphs[0]
        toks, _ = line_tokens(ftr['line'], model, left, use_tabs=False)
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        emit_runs(fp, merge_tokens(toks), '宋体')

    all_lines = [ln for info in model['pages'] for ln in info['lines']]
    doc_autospace = para_autospace(all_lines)
    doc_autospace = True if doc_autospace is None else doc_autospace
    prev_bottom = None  # 上一块在 PDF 中的下沿（box 坐标）
    prev_page = None
    stats = collections.Counter()

    def gap_before(top_y, page, page_break):
        if prev_page is None or page_break or page != prev_page:
            return max(0.0, top_y - top_m)
        return max(0.0, top_y - prev_bottom)

    for blk in blocks:
        if blk['kind'] == 'para':
            lines = blk['lines']
            L = para_line_spacing(blk, model)
            first = lines[0]
            fl0 = blk['flags'][0]
            if fl0['centered'] and any(c.get('underline') for ln in lines for c in ln.chars):
                # 含填空的居中行改成"左对齐 + 缩进到原位置"，这样行尾填空能用带下划线的制表符
                fl0 = dict(fl0, centered=False)
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(round(L * 2) / 2)
            sb = gap_before(box_top(first, L), first.page, blk['page_break'])
            if blk['page_break']:
                pf.page_break_before = True
            pf.space_before = Pt(round(min(sb, 400) * 2) / 2)
            pf.space_after = Pt(0)
            pf.widow_control = False
            asp = para_autospace(lines)
            set_autospace(p, doc_autospace if asp is None else asp)
            multi_full = len(lines) > 1 and all(f['full'] for f in blk['flags'][:-1])
            if fl0['centered']:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif fl0['right']:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            elif multi_full:
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            para_left = left
            if not fl0['centered'] and not fl0['right']:
                rest = [ln.x0 for ln in lines[1:]]
                base = min(rest) if rest else left
                li = max(0.0, base - left) if rest else 0.0
                fi = first.x0 - left - li
                if li > 0.3 * first.size:
                    pf.left_indent = Pt(round(li, 1))
                else:
                    li = 0.0
                if abs(fi) > 0.3 * first.size:
                    pf.first_line_indent = Pt(round(fi, 1))
                para_left = left + li
            all_runs, tabs = [], []
            for i, ln in enumerate(lines):
                toks, tb = line_tokens(ln, model, para_left, use_tabs=not fl0['centered'])
                if i == 0:
                    tabs.extend(tb)
                else:
                    # 行间衔接：西文单词间补空格
                    prev_txt = lines[i - 1].text.rstrip()
                    if prev_txt and re.match(r'[A-Za-z0-9,.;:]', prev_txt[-1]) and re.match(r'[A-Za-z0-9]', ln.text.lstrip()[:1] or ' '):
                        toks.insert(0, (' ', None))
                    tabs.extend(tb)
                all_runs.extend(toks)
            for tpos in sorted(set(round(t, 1) for t in tabs)):
                if tpos > 0:
                    pf.tab_stops.add_tab_stop(Pt(tpos), WD_TAB_ALIGNMENT.LEFT)
            emit_runs(p, merge_tokens(all_runs), '宋体')
            last = lines[-1]
            prev_bottom = box_top(last, L) + L
            prev_page = last.page
            stats['paragraphs'] += 1
            stats['emphasis'] += sum(1 for ln in lines for c in ln.chars if c.get('emph'))
            stats['blanks'] += sum(1 for ln in lines for c in ln.chars if c.get('underline'))

        elif blk['kind'] == 'image':
            obj = blk['obj']
            x0, y0, x1, y1 = obj['bbox']
            # 小于 2pt 的段落承载图片：行距设为 single，避免固定行距裁掉图片
            p = doc.add_paragraph()
            pf = p.paragraph_format
            sb = gap_before(y0, blk['page'], blk['page_break'])
            if blk['page_break']:
                pf.page_break_before = True
            pf.space_before = Pt(round(min(sb, 400) * 2) / 2)
            pf.space_after = Pt(0)
            pf.line_spacing = 1.0
            mid = (x0 + x1) / 2
            if abs(mid - (left + right) / 2) < 0.05 * (right - left) and x0 - left > 30:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif x0 - left > 2:
                pf.left_indent = Pt(round(x0 - left, 1))
            width_pt = min(x1 - x0, right - left)
            p.add_run().add_picture(obj['path'], width=Pt(width_pt))
            prev_bottom = y1
            prev_page = blk['page']
            stats['images'] += 1

        elif blk['kind'] == 'table':
            obj = blk['obj']
            sb = gap_before(obj['bbox'][1], blk['page'], blk['page_break'])
            # 表格前放一个极小段落承载段前距/分页
            sp = doc.add_paragraph()
            spf = sp.paragraph_format
            spf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            spf.line_spacing = Pt(1)
            spf.space_before = Pt(round(max(0.0, sb - 1) * 2) / 2)
            spf.space_after = Pt(0)
            if blk['page_break']:
                spf.page_break_before = True
            build_table(doc, obj, model)
            prev_bottom = obj['bbox'][3]
            prev_page = blk['page']
            stats['tables'] += 1

    K.save(doc, out_path)
    return stats


def build_table(doc, t, model):
    from . import docxkit as K
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.enum.table import WD_ALIGN_VERTICAL

    def uniq(vals, tol=2.0):
        out = []
        for v in sorted(vals):
            if not out or v - out[-1] > tol:
                out.append(v)
        return out
    cells = t['cells'] or [t['bbox']]
    xs = uniq([c[0] for c in cells] + [c[2] for c in cells])
    ys = uniq([c[1] for c in cells] + [c[3] for c in cells])
    ncol, nrow = max(1, len(xs) - 1), max(1, len(ys) - 1)

    def idx(vals, v):
        return min(range(len(vals)), key=lambda i: abs(vals[i] - v))
    table = doc.add_table(rows=nrow, cols=ncol)
    widths = [(xs[i + 1] - xs[i]) / K.PT_PER_CM for i in range(ncol)]
    K.set_col_widths(table, widths)
    indent = xs[0] - model['left']
    if abs(indent) > 1:
        ind = K.OxmlElement('w:tblInd')
        ind.set(K.qn('w:w'), str(int(indent * 20)))
        ind.set(K.qn('w:type'), 'dxa')
        table._tbl.tblPr.append(ind)
    # 单元格边距收小，贴近 PDF
    mar = K.OxmlElement('w:tblCellMar')
    for side, v in (('left', 60), ('right', 60), ('top', 0), ('bottom', 0)):
        el = K.OxmlElement('w:' + side)
        el.set(K.qn('w:w'), str(v))
        el.set(K.qn('w:type'), 'dxa')
        mar.append(el)
    table._tbl.tblPr.append(mar)
    for r in range(nrow):
        K.set_row_height(table.rows[r], (ys[r + 1] - ys[r]) / K.PT_PER_CM, 'atLeast')
    done = set()
    for cb in sorted(cells, key=lambda c: (c[1], c[0])):
        c0, c1 = idx(xs, cb[0]), idx(xs, cb[2])
        r0, r1 = idx(ys, cb[1]), idx(ys, cb[3])
        if c1 <= c0 or r1 <= r0 or (r0, c0) in done:
            continue
        cell = table.cell(r0, c0)
        if c1 - c0 > 1 or r1 - r0 > 1:
            cell = cell.merge(table.cell(r1 - 1, c1 - 1))
        for rr in range(r0, r1):
            for cc in range(c0, c1):
                done.add((rr, cc))
        chars = [c for c in t.get('chars', []) if inside(c, cb)]
        lines = group_lines(0, chars)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        if lines:
            ctop = lines[0].top - cb[1]
            cbot = cb[3] - lines[-1].bottom
            if ctop > 4 and abs(ctop - cbot) < 0.35 * (cb[3] - cb[1]):
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        for i, ln in enumerate(lines):
            p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
            pf = p.paragraph_format
            pf.space_before = Pt(0 if i else max(0.0, min(6.0, ln.top - cb[1] - 2)) if cell.vertical_alignment == WD_ALIGN_VERTICAL.TOP else 0)
            pf.space_after = Pt(0)
            if i + 1 < len(lines):
                L = max(lines[i + 1].top - ln.top, ln.size * 1.05)
            else:
                L = max(ln.size * 1.3, ln.size + 2)
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(round(L * 2) / 2)
            mid = (ln.x0 + ln.x1) / 2
            if abs(mid - (cb[0] + cb[2]) / 2) < 0.12 * (cb[2] - cb[0]) and ln.x0 - cb[0] > 6:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            toks, _ = line_tokens(ln, model, cb[0], use_tabs=False)
            emit_runs(p, merge_tokens(toks), '宋体')
        K.set_cell_borders(cell, sz=4)
    return table



# ============================================================ 对外接口
def pdf_to_docx(pdf, output=None, page_breaks=True):
    """把 PDF 转成可编辑 docx，返回报告 dict（output、页数、段落/表格/图片/着重号/填空数、notes、warnings）。"""
    out = output or default_out(pdf)
    img_dir = tempfile.mkdtemp(prefix='pdf2word_img_')
    try:
        model = analyze(pdf, img_dir)
        stats = build_docx(model, out, page_breaks=page_breaks)
    finally:
        shutil.rmtree(img_dir, ignore_errors=True)
    rep = {'output': out, 'pages': len(model['pages']), 'body_size': model.get('body_size'),
           'header': model['header']['line'].text.strip() if model.get('header') else None}
    rep.update(stats)
    if model['warnings']:
        rep['warnings'] = model['warnings']
    for info in model['pages']:
        for im in info['images']:
            rep.setdefault('notes', []).append('第 %d 页有位图（%.0f×%.0fpt），已原样插入；若是表格/文字截图，需要手工重建' % (
                info['no'] + 1, im['bbox'][2] - im['bbox'][0], im['bbox'][3] - im['bbox'][1]))
        for d in info['drawings']:
            rep.setdefault('notes', []).append('第 %d 页有矢量图，已截成图片插入' % (info['no'] + 1))
    return rep


def inspect_pdf(pdf, outdir):
    """导出页面截图 page-N.png 与结构清单 structure.txt，供手工精修参考。"""
    import pypdfium2 as pdfium
    os.makedirs(outdir, exist_ok=True)
    doc = pdfium.PdfDocument(pdf)
    images = []
    for i in range(len(doc)):
        p = os.path.join(outdir, 'page-%d.png' % (i + 1))
        doc[i].render(scale=2).to_pil().save(p)
        images.append(p)
    model = analyze(pdf, os.path.join(outdir, 'crops'))
    rows = ['页面 %.1f×%.1fpt  正文字号 %s  版心 x[%.1f, %.1f] y[%.1f, %.1f]  行距表 %s' % (
        model['page_w'], model['page_h'], model['body_size'], model['left'], model['right'],
        model['top'], model['bottom'], model['pitch'])]
    if model.get('header'):
        rows.append('页眉: %r  横线=%s' % (model['header']['line'].text.strip(), model['header']['rule']))
    if model.get('footer'):
        rows.append('页脚: %r  页码=%s' % (model['footer']['line'].text.strip(), model['footer']['page_number']))
    for info in model['pages']:
        rows.append('\n===== 第 %d 页 =====' % (info['no'] + 1))
        items = [(ln.top, 'L', ln) for ln in info['lines']] + [(t['bbox'][1], 'T', t) for t in info['tables']] + \
                [(im['bbox'][1], 'I', im) for im in info['images']] + [(d['bbox'][1], 'D', d) for d in info['drawings']]
        for _, k, o in sorted(items, key=lambda x: x[0]):
            if k == 'L':
                fams = collections.Counter(font_family(c.get('fontname')) for c in o.visible)
                cols = set(to_rgb(c.get('non_stroking_color')) for c in o.visible) - {None}
                txt = ''
                for c in o.chars:
                    if c.get('underline'):
                        txt += '＿' * c['n']
                    elif c.get('emph'):
                        txt += '[%s]' % c['text']
                    else:
                        txt += c['text']
                rows.append('L top=%6.1f x=%6.1f-%6.1f %4.1fpt %s%s | %s' % (
                    o.top, o.x0, o.x1, o.size, '/'.join(fams), (' color=%s' % list(cols)) if cols else '', txt.rstrip()))
            elif k == 'T':
                rows.append('T bbox=%s cells=%d text=%r' % ([round(v, 1) for v in o['bbox']], len(o['cells']),
                                                             ''.join(c['text'] for c in o.get('chars', []))[:80]))
            else:
                rows.append('%s bbox=%s -> %s' % ('图片' if k == 'I' else '矢量图', [round(v, 1) for v in o['bbox']], o.get('path')))
    txt_path = os.path.join(outdir, 'structure.txt')
    with open(txt_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(rows) + '\n')
    return {'outdir': outdir, 'structure': txt_path, 'pages': len(doc), 'page_images': images}
