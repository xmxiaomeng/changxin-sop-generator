# -*- coding: utf-8 -*-
"""按“新版SOP模版”生成作业指导书（xlsx）。

用法：  python make_sop.py 内容.json 输出.xlsx [模板.xlsx]
        python make_sop.py --preview 内容.json 预览.png      只画步骤区照片和标注，用来检查框得准不准
生成 Excel 只用 Python 自带库；装了 Pillow 会自动摆正手机照片方向并压缩，预览必须有 Pillow。
做法：复制模板里那一页（行高、列宽、合并格、logo、防护用品图都原样保留），
每 3 个步骤一页，往格子里填字、往图区放照片和红框/红叉/红字标注。
"""
import sys, os, json, re, zipfile, io, math, struct, datetime
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TEMPLATE = os.path.join(HERE, 'template', '新版SOP模版.xlsx')

EMU_PER_CHAR = 68577          # 列宽 1 个字符 ≈ 68577 EMU（按模板里防护用品图的实际位置反推）
EMU_PER_PT = 12700
BLOCK_ROWS = (13, 23, 33)     # 每页 3 个步骤块的起始行
GRID_COL0 = 5                 # E 列
CELLS_PER_STEP = 5            # 每个步骤横向最多 5 大格，每格 8 列
RED = 'FF0000'
WARN = []


def warn(msg):
    WARN.append(msg)


# ---------- 基础工具 ----------
def col2n(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def n2col(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def split_ref(ref):
    m = re.match(r'([A-Z]+)(\d+)$', ref)
    return col2n(m.group(1)), int(m.group(2))


def text_units(s):
    """估算字宽：汉字/全角算 1，英文数字算 0.55。"""
    return sum(1 if ord(ch) > 0x2E80 else 0.55 for ch in s)


def fits(text, width_chars, lines):
    used = 0
    for para in text.split('\n'):
        used += max(1, math.ceil(text_units(para) / width_chars))
    return used <= lines


# ---------- 样式 ----------
class Styles:
    def __init__(self, xml):
        self.xml = xml
        fonts_m = re.search(r'<fonts[^>]*>(.*?)</fonts>', xml, re.S)
        self.fonts = re.findall(r'<font>.*?</font>|<font/>', fonts_m.group(1), re.S)
        xfs_m = re.search(r'<cellXfs[^>]*>(.*?)</cellXfs>', xml, re.S)
        self.xfs = re.findall(r'<xf [^>]*/>|<xf [^>]*>.*?</xf>', xfs_m.group(1), re.S)
        self.cache = {}

    def font_id(self, size, red=False, bold=False, name='宋体'):
        f = '<font>%s<sz val="%s"/><color %s/><name val="%s"/><charset val="134"/></font>' % (
            '<b/>' if bold else '', size, 'rgb="FF%s"' % RED if red else 'theme="1"', name)
        if f not in self.fonts:
            self.fonts.append(f)
        return self.fonts.index(f)

    def derive(self, base, size=12, red=False, bold=False, name='宋体', h='center', v='center'):
        key = (base, size, red, bold, name, h, v)
        if key in self.cache:
            return self.cache[key]
        x = self.xfs[base]
        fid = self.font_id(size, red, bold, name)
        x = re.sub(r'fontId="\d+"', 'fontId="%d"' % fid, x)
        if 'applyFont' not in x:
            x = x.replace('<xf ', '<xf applyFont="1" ', 1)
        if 'applyAlignment' not in x:
            x = x.replace('<xf ', '<xf applyAlignment="1" ', 1)
        al = '<alignment horizontal="%s" vertical="%s" wrapText="1"/>' % (h, v)
        x = re.sub(r'<alignment[^>]*/>', al, x)
        if '<alignment' not in x:
            x = x[:-2] + '>' + al + '</xf>' if x.endswith('/>') else x.replace('</xf>', al + '</xf>')
        self.xfs.append(x)
        self.cache[key] = len(self.xfs) - 1
        return self.cache[key]

    def dump(self):
        xml = re.sub(r'<fonts[^>]*>.*?</fonts>',
                     lambda m: '<fonts count="%d">%s</fonts>' % (len(self.fonts), ''.join(self.fonts)),
                     self.xml, count=1, flags=re.S)
        xml = re.sub(r'<cellXfs[^>]*>.*?</cellXfs>',
                     lambda m: '<cellXfs count="%d">%s</cellXfs>' % (len(self.xfs), ''.join(self.xfs)),
                     xml, count=1, flags=re.S)
        return xml


class Strings:
    def __init__(self, xml):
        self.head = xml[:xml.find('<sst')]
        self.items = re.findall(r'<si>.*?</si>|<si/>', xml, re.S)

    def add(self, text):
        t = escape(text).replace('\n', '&#10;')
        self.items.append('<si><t xml:space="preserve">%s</t></si>' % t)
        return len(self.items) - 1

    def dump(self):
        return (self.head + '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'count="%d" uniqueCount="%d">%s</sst>' % (len(self.items), len(self.items), ''.join(self.items)))


# ---------- 工作表 ----------
class Sheet:
    def __init__(self, xml, styles, strings):
        self.xml, self.st, self.ss = xml, styles, strings

    def cell_style(self, ref):
        m = re.search(r'<c r="%s"(?: s="(\d+)")?' % ref, self.xml)
        return int(m.group(1)) if m and m.group(1) else 0

    def _replace_cell(self, ref, new):
        pat = re.compile(r'<c r="%s"(?: [^>]*?)?(?:/>|>.*?</c>)' % ref, re.S)
        if pat.search(self.xml):
            self.xml = pat.sub(new, self.xml, count=1)
            return
        col, row = split_ref(ref)
        rm = re.search(r'<row r="%d"[^>]*?(?:/>|>(.*?)</row>)' % row, self.xml, re.S)
        if not rm:
            raise ValueError('模板里找不到第 %d 行' % row)
        body = rm.group(1) or ''
        cells = list(re.finditer(r'<c r="([A-Z]+)\d+"', body))
        pos = len(body)
        for c in cells:
            if col2n(c.group(1)) > col:
                pos = c.start()
                break
        start = rm.start(1) if rm.group(1) is not None else None
        if start is None:
            full = rm.group(0)[:-2] + '>' + new + '</row>'
            self.xml = self.xml[:rm.start()] + full + self.xml[rm.end():]
        else:
            self.xml = self.xml[:start + pos] + new + self.xml[start + pos:]

    def set(self, ref, text, style=None):
        s = self.cell_style(ref) if style is None else style
        if text is None or text == '':
            self._replace_cell(ref, '<c r="%s" s="%d"/>' % (ref, s))
        else:
            idx = self.ss.add(str(text))
            self._replace_cell(ref, '<c r="%s" s="%d" t="s"><v>%d</v></c>' % (ref, s, idx))

    def set_fit(self, ref, text, width_chars, lines_at_12, red=True, h='center', v='center', name='宋体'):
        """字号固定 12 号，绝不缩小（小萌要求）。估计放不下时只提醒精简措辞，精简不了就照原样放。"""
        base = self.cell_style(ref)
        if text and not fits(text, width_chars, int(lines_at_12 + 0.05)):
            warn('“%s”可能超出 %s 格子，能精简就精简措辞，实在不行就保持原样（不改字号）' % (text[:20], ref))
        self.set(ref, text, self.st.derive(base, size=12, red=red, h=h, v=v, name=name))

    # 合并区
    def merges(self):
        return re.findall(r'<mergeCell ref="([^"]+)"/>', self.xml)

    def set_merges(self, refs):
        body = '<mergeCells count="%d">%s</mergeCells>' % (
            len(refs), ''.join('<mergeCell ref="%s"/>' % r for r in refs))
        self.xml = re.sub(r'<mergeCells[^>]*>.*?</mergeCells>', body, self.xml, count=1, flags=re.S)


# ---------- 图片 ----------
def image_size(data):
    if data[:8] == b'\x89PNG\r\n\x1a\n':
        return struct.unpack('>II', data[16:24])
    if data[:2] == b'\xff\xd8':
        i = 2
        while i < len(data):
            if data[i] != 0xFF:
                i += 1
                continue
            mk = data[i + 1]
            if mk in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack('>HH', data[i + 5:i + 9])
                return w, h
            seg = struct.unpack('>H', data[i + 2:i + 4])[0]
            i += 2 + seg
    raise ValueError('只支持 jpg / png 图片')


def load_image(path):
    """返回 (字节, 扩展名, 宽, 高)。有 Pillow 就摆正方向、缩到长边 1600 像素。读不了的格式抛 ValueError。"""
    with open(path, 'rb') as f:
        data = f.read()
    try:
        from PIL import Image, ImageOps
    except ImportError:
        warn('电脑上没有 Pillow：照片没压缩，手机竖拍的照片可能是横着的，请打开检查')
        w, h = image_size(data)
        return data, 'png' if data[:4] == b'\x89PNG' else 'jpeg', w, h
    try:
        from pillow_heif import register_heif_opener      # 苹果手机的 HEIC 照片，装了才支持
        register_heif_opener()
    except ImportError:
        pass
    try:
        im = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
        if im.mode in ('RGBA', 'LA', 'P', 'PA'):          # 透明底垫白，不然会变黑
            im = im.convert('RGBA')
            im = Image.alpha_composite(Image.new('RGBA', im.size, 'white'), im)
        im = im.convert('RGB')
    except OSError:
        raise ValueError('图片打不开')
    im.thumbnail((1600, 1600))
    buf = io.BytesIO()
    im.save(buf, 'JPEG', quality=85)
    return buf.getvalue(), 'jpeg', im.size[0], im.size[1]


MAX_STRETCH = 1.5 # 照片拉伸变形去填满格子，长宽比最多改变 1.5 倍（小萌手工做的 SOP 就是这样处理的）
MAX_CROP = 0.22   # 拉到头还填不满的才裁边，每边最多裁掉原图的 22%，避免裁掉要点


def _auto_crop(pw, ph, cw, ch, im):
    """拉伸 MAX_STRETCH 倍还填不满格子时，算要裁掉的边 (左,上,右,下)。每一边最多裁 MAX_CROP；
    红框、箭头及周围一圈不裁，放不下就宁可留白。focus 是要保留的中心（原图比例）。"""
    focus = im.get('focus', (0.5, 0.5))
    boxes, arrows = im.get('boxes', []), im.get('arrows', [])

    def cut_axis(k, need):                        # k=0 左右，k=1 上下；need 是想裁掉的总比例
        pts = [v for b in boxes for v in (b[k], b[k] + b[k + 2])] + [v for a in arrows for v in (a[k], a[k + 2])]
        lo = min(MAX_CROP, max(min(pts) - 0.05, 0)) if pts else MAX_CROP
        hi = min(MAX_CROP, max(1 - max(pts) - 0.05, 0)) if pts else MAX_CROP
        cut = min(max(need, 0), lo + hi)
        first = min(max(focus[k] - (1 - cut) / 2, cut - hi, 0), lo, cut)
        return first, cut - first

    ia, ca = pw / ph, cw / ch
    if ia > ca:                                   # 图太宽，左右裁
        l, r = cut_axis(0, 1 - ca / ia * MAX_STRETCH)
        return (l, 0, r, 0)
    t, b = cut_axis(1, 1 - ia / ca * MAX_STRETCH)               # 图太高，上下裁
    return (0, t, 0, b)


def layout(items, bx, by, bw, bh):
    """items=[(rid, 宽, 高, 设置)]；在框 (bx,by,bw,bh) 里排版。
    依次试 1×n、2×…… 各种行列数，选照片变形最少、显示最大的方案；每张图拉伸填满自己那块，不够再裁边。
    单张图设置里写了 crop=[左,上,右,下] 就按它裁；写 focus=[x,y] 指定保留中心；crop=false 不裁。"""
    n = len(items)
    gap = bh * 0.03
    best = None
    for rows in range(1, n + 1):
        cols = math.ceil(n / rows)
        if (rows - 1) * cols >= n:
            continue
        cw = (bw - gap * (cols - 1)) / cols
        ch = (bh - gap * (rows - 1)) / rows
        placed, area = [], 0
        for k, (rid, pw, ph, im) in enumerate(items):
            c = im.get('crop', None)
            if c is False:
                crop = (0, 0, 0, 0)
            elif c:
                crop = tuple(c)
            else:
                crop = _auto_crop(pw, ph, cw, ch, im)
            vw, vh = pw * (1 - crop[0] - crop[2]), ph * (1 - crop[1] - crop[3])
            sc = min(cw / vw, ch / vh)
            w, h = vw * sc, vh * sc
            area += w * h                         # 按不变形时的大小比较，选最合适的行列数
            w, h = min(cw, w * MAX_STRETCH), min(ch, h * MAX_STRETCH)
            placed.append((rid, w, h, crop, im))
        if best is None or area > best[0] * 1.02:
            best = (area, rows, cols, cw, ch, placed)
    _, rows, cols, cw, ch, placed = best
    out = []
    for k, (rid, w, h, crop, im) in enumerate(placed):
        r, c = divmod(k, cols)
        in_row = min(cols, n - r * cols)          # 最后一行不满时居中
        row_w = in_row * cw + (in_row - 1) * gap
        x0 = bx + (bw - row_w) / 2
        tot_h = rows * ch + (rows - 1) * gap
        y0 = by + (bh - tot_h) / 2
        x = x0 + c * (cw + gap) + (cw - w) / 2
        y = y0 + r * (ch + gap) + (ch - h) / 2
        out.append((rid, (x, y, w, h), crop, im))
    return out


def photo_areas(cell):
    """一格里的照片区：[(从第几列起, 占几列, 照片)]。影响有自己的照片时，左半放问题、右半放影响；否则整格共用。"""
    n = cell.get('span', 1) * 8
    if cell.get('effect_images'):
        return [(0, n // 2, cell.get('images', [])), (n // 2, n - n // 2, cell['effect_images'])]
    return [(0, n, cell.get('images', []))]


def place_marks(img, crop, x, y, w, h):
    """把一张照片的标注换算成实际位置（Excel 和预览共用，保证两边一致）。标注都收在图内。
    返回 [('box', x, y, w, h) | ('arrow', x1, y1, x2, y2) | ('cross', x, y, 边长) | ('text', 字, 中心x, 中心y)]"""
    cl, ct, cr, cb = crop
    X = lambda f: x + (f - cl) / (1 - cl - cr) * w
    Y = lambda f: y + (f - ct) / (1 - ct - cb) * h
    clamp = lambda v, lo, hi: min(max(v, lo), hi)
    out = []
    for bx, by, bw, bh in img.get('boxes', []):
        x1, y1 = clamp(X(bx), x, x + w), clamp(Y(by), y, y + h)
        x2, y2 = clamp(X(bx + bw), x, x + w), clamp(Y(by + bh), y, y + h)
        if x2 - x1 > w * 0.03 and y2 - y1 > h * 0.03:
            out.append(('box', x1, y1, x2 - x1, y2 - y1))
        else:
            warn('%s 有个红框太小或被裁到图外，没画出来' % img.get('file', ''))
    for x1, y1, x2, y2 in img.get('arrows', []):
        out.append(('arrow', clamp(X(x1), x, x + w), clamp(Y(y1), y, y + h),
                    clamp(X(x2), x, x + w), clamp(Y(y2), y, y + h)))
    if img.get('mark') == 'ng':
        s = min(w, h) * 0.32
        cx, cy = img.get('cross', [0.82, 0.2])
        out.append(('cross', clamp(X(cx), x + s / 2, x + w - s / 2) - s / 2,
                    clamp(Y(cy), y + s / 2, y + h - s / 2) - s / 2, s))
    for lb in img.get('labels', []):
        if isinstance(lb, str):
            lb = {'text': lb}
        tw = text_units(lb['text']) * 12 * EMU_PER_PT * 1.05 + 4 * EMU_PER_PT
        if tw > w:
            warn('红字“%s”比照片还宽，请精简' % lb['text'])
        lx = x + w / 2 if tw >= w else clamp(X(lb.get('x', 0.5)), x + tw / 2, x + w - tw / 2)
        out.append(('text', lb['text'], lx, clamp(Y(lb.get('y', 0.88)), y + 0.08 * h, y + 0.92 * h)))
    return out


class Geometry:
    """用模板的列宽、行高算每个格子的 EMU 位置。"""

    def __init__(self, sheet_xml):
        self.colw = {}
        for m in re.finditer(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', sheet_xml):
            for c in range(int(m.group(1)), int(m.group(2)) + 1):
                self.colw[c] = float(m.group(3))
        dm = re.search(r'defaultColWidth="([\d.]+)"', sheet_xml)
        self.defw = float(dm.group(1)) if dm else 9.0
        self.rowh = {}
        for m in re.finditer(r'<row r="(\d+)"[^>]*?ht="([\d.]+)"', sheet_xml):
            self.rowh[int(m.group(1))] = float(m.group(2))
        dm = re.search(r'defaultRowHeight="([\d.]+)"', sheet_xml)
        self.defh = float(dm.group(1)) if dm else 13.8

    def cw(self, c):
        return self.colw.get(c, self.defw) * EMU_PER_CHAR

    def rh(self, r):
        return self.rowh.get(r, self.defh) * EMU_PER_PT

    def x(self, c):           # 第 c 列（1 起）左边
        return sum(self.cw(i) for i in range(1, c))

    def y(self, r):
        return sum(self.rh(i) for i in range(1, r))

    def cell_of_x(self, x):
        c, acc = 1, 0
        while acc + self.cw(c) <= x:
            acc += self.cw(c)
            c += 1
        return c - 1, int(x - acc)     # 0 起列号, 偏移

    def cell_of_y(self, y):
        r, acc = 1, 0
        while acc + self.rh(r) <= y:
            acc += self.rh(r)
            r += 1
        return r - 1, int(y - acc)


class Drawing:
    A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

    def __init__(self, base_xml, geo):
        self.base = base_xml
        self.geo = geo
        self.parts = []
        self.media = []         # (rId, 文件名)
        self.nid = 1000

    def _id(self):
        self.nid += 1
        return self.nid

    @staticmethod
    def _xfrm(x, y, w, h, child=False):
        s = '<a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/>' % (x, y, w, h)
        if child:
            s += '<a:chOff x="%d" y="%d"/><a:chExt cx="%d" cy="%d"/>' % (x, y, w, h)
        return s + '</a:xfrm>'

    def _shape(self, prst, x, y, w, h, fill=None, line=None):
        i = self._id()
        f = '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % fill if fill else '<a:noFill/>'
        ln = ('<a:ln w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>' % line
              if line else '<a:ln><a:noFill/></a:ln>')
        return ('<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="%d" name="标注 %d"/><xdr:cNvSpPr/></xdr:nvSpPr>'
                '<xdr:spPr>%s<a:prstGeom prst="%s"><a:avLst/></a:prstGeom>%s%s</xdr:spPr></xdr:sp>'
                % (i, i, self._xfrm(x, y, w, h), prst, f, ln))

    def _arrow(self, x1, y1, x2, y2):
        i = self._id()
        fh = ' flipH="1"' if x2 < x1 else ''
        fv = ' flipV="1"' if y2 < y1 else ''
        x, y = min(x1, x2), min(y1, y2)
        w, h = max(abs(x2 - x1), 1), max(abs(y2 - y1), 1)
        return ('<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="%d" name="箭头 %d"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>'
                '<xdr:spPr><a:xfrm%s%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>'
                '<a:ln w="31750"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:tailEnd type="triangle" w="med" len="med"/></a:ln>'
                '</xdr:spPr></xdr:cxnSp>' % (i, i, fh, fv, x, y, w, h, RED))

    def _text(self, text, cx, cy, size=12):
        i = self._id()
        w = int(text_units(text) * size * EMU_PER_PT * 1.05 + 4 * EMU_PER_PT)
        h = int(size * EMU_PER_PT * 1.6)
        x, y = int(cx - w / 2), int(cy - h / 2)
        return ('<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="%d" name="文本框 %d"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>'
                '<xdr:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                '<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="70000"/></a:srgbClr></a:solidFill><a:ln><a:noFill/></a:ln></xdr:spPr>'
                '<xdr:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/>'
                '<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="zh-CN" altLang="en-US" sz="%d" b="1">'
                '<a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:latin typeface="宋体"/><a:ea typeface="宋体"/></a:rPr>'
                '<a:t>%s</a:t></a:r></a:p></xdr:txBody></xdr:sp>'
                % (i, i, self._xfrm(x, y, w, h), size * 100, RED, escape(text)))

    def add_picture(self, rid, x, y, w, h, img, crop=(0, 0, 0, 0)):
        """图片 + 红框/红叉/红字，组合在一起，拖动时一起走。
        crop=(左,上,右,下) 裁掉的比例，用 srcRect 实现，在 WPS 里还能再调；标注坐标按原图比例换算。"""
        src = ('<a:srcRect l="%d" t="%d" r="%d" b="%d"/>' % tuple(round(v * 100000) for v in crop)
               if any(crop) else '')
        kids = []
        pid = self._id()
        kids.append('<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="%d" name="图片 %d"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/>'
                    '</xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="%s"/>%s<a:stretch><a:fillRect/></a:stretch>'
                    '</xdr:blipFill><xdr:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
                    % (pid, pid, rid, src, self._xfrm(x, y, w, h)))
        for kind, *v in place_marks(img, crop, x, y, w, h):
            if kind == 'box':
                kids.append(self._shape('rect', *v, line=(28575, RED)))
            elif kind == 'arrow':
                kids.append(self._arrow(*v))
            elif kind == 'cross':
                kids.append(self._shape('mathMultiply', v[0], v[1], v[2], v[2], fill=RED))
            else:
                kids.append(self._text(*v))
        if len(kids) == 1:
            body = kids[0]
        else:
            gid = self._id()
            body = ('<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="%d" name="组合 %d"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>'
                    '<xdr:grpSpPr>%s</xdr:grpSpPr>%s</xdr:grpSp>' % (gid, gid, self._xfrm(x, y, w, h, True), ''.join(kids)))
        c, co = self.geo.cell_of_x(x)
        r, ro = self.geo.cell_of_y(y)
        self.parts.append('<xdr:oneCellAnchor><xdr:from><xdr:col>%d</xdr:col><xdr:colOff>%d</xdr:colOff>'
                          '<xdr:row>%d</xdr:row><xdr:rowOff>%d</xdr:rowOff></xdr:from><xdr:ext cx="%d" cy="%d"/>%s'
                          '<xdr:clientData/></xdr:oneCellAnchor>' % (c, co, r, ro, w, h, body))

    def dump(self):
        x = re.sub(r'(\b(?:x|y|cx|cy)=")(-?\d+)\.\d+"', r'\1\2"', ''.join(self.parts))
        return self.base.replace('</xdr:wsDr>', x + '</xdr:wsDr>')


# ---------- 主流程 ----------
def expand(steps):
    """一行固定 5 格。超过的先停下来让制作人决定；制作人同意续行（步骤里写 "allow_extra": true）后，
    多出来的接到下一块，左侧写“步骤N（续）”，后面的步骤号不变。"""
    out, over = [], []
    for i, step in enumerate(steps, 1):
        label = step.get('label') or '步骤%d' % i
        blocks, used, starts, total = [[]], [0], {}, 0        # starts：整步里第几格起 → 占几格
        for cell in step.get('cells', []):
            sp = min(max(1, int(cell.get('span', 1))), CELLS_PER_STEP)
            if used[-1] + sp > CELLS_PER_STEP:
                blocks.append([])
                used.append(0)
            blocks[-1].append(dict(cell, span=sp))
            used[-1] += sp
            starts[total] = sp
            total += sp
        confirms = step.get('confirm', [])
        confs = [[] for _ in blocks]
        b, room, ci = 0, used[0], 0                           # room：当前块还能放几格确认事项
        last = len(blocks) - 1
        if last == 0:
            room = CELLS_PER_STEP
        for cf in [confirms] if isinstance(confirms, str) else confirms:
            cf = {'text': cf} if isinstance(cf, str) else cf
            left = max(1, int(cf.get('span', starts.get(ci, 1))))
            ci += left
            while left:                                       # 跨到下一块的，两边都写上
                if not room:
                    b += 1
                    if b == len(blocks):
                        blocks.append([])
                        confs.append([])
                    room = used[b] if b < last else CELLS_PER_STEP
                n = min(left, room)
                confs[b].append(dict(cf, span=n))
                left -= n
                room -= n
        if len(blocks) > 1 and step.get('allow_extra') is not True:
            over.append('步骤%d（图片 %d 格，确认事项 %d 格）' % (i, total, ci))
        for k, cells in enumerate(blocks):
            out.append({'name': step.get('name', ''), 'label': label + ('（续）' if k else ''),
                        'cells': cells, 'confirm': confs[k], 'no': i})
    if over:
        raise ValueError('没有生成：%s 超过一行 5 格。先压缩到 5 格以内（合并同类内容、几张图放一格）；'
                         '压不下来就问制作人怎么改，不要自己删内容' % '、'.join(over))
    return out


def build(spec, out_path, template):
    zin = zipfile.ZipFile(template)
    files = {n: zin.read(n) for n in zin.namelist() if not n.endswith('/')}
    st = Styles(files['xl/styles.xml'].decode('utf-8'))
    ss = Strings(files['xl/sharedStrings.xml'].decode('utf-8'))
    tpl_sheet = files['xl/worksheets/sheet1.xml'].decode('utf-8')
    tpl_drawing = files['xl/drawings/drawing1.xml'].decode('utf-8')
    tpl_drel = files['xl/drawings/_rels/drawing1.xml.rels'].decode('utf-8')
    geo = Geometry(tpl_sheet)

    steps = expand(spec['steps'])
    if not steps:
        raise ValueError('没有步骤')
    pages = math.ceil(len(steps) / 3)
    g = lambda k, d='': spec.get(k, d)
    header = g('header', {})
    cautions = g('cautions', [])
    caution_text = '\n'.join('%d.%s' % (i + 1, re.sub(r'^\s*\d+[.、．]\s*', '', c)) for i, c in enumerate(cautions))
    if text_units(caution_text) > 650:
        warn('右侧注意事项约 %d 字，可能和防护用品图重叠，建议精简' % text_units(caution_text))
    ng = g('ng_handling', [])
    ng_text = '\n'.join('%d.%s' % (i + 1, re.sub(r'^\s*\d+[.、．]\s*', '', c)) for i, c in enumerate(ng))

    new_files = {k: v for k, v in files.items()
                 if not k.startswith(('xl/worksheets/', 'xl/drawings/'))}
    media_n = 0
    sheets_meta = []
    lost = []                 # 缺的、读不了的照片：有就不生成，免得交出缺图的 SOP

    for p in range(pages):
        sh = Sheet(tpl_sheet, st, ss)
        if p > 0:
            sh.xml = sh.xml.replace('tabSelected="1" ', '')
        # 表头
        sh.set('F4', g('title'))
        sh.set('AD5', '适用产品：  ' + (g('product') or '【待确认：适用产品】'))
        sh.set('AN5', '页码：  P%d/%d' % (p + 1, pages))
        hdr_cells = {'equipment': 'B8', 'control_value': 'I8', 'control_method': 'L8', 'process': 'P8',
                     'special': 'T8', 'special_mark': 'Y8', 'startup_check': 'AC8', 'instrument': 'AG8',
                     'material': 'AN8'}
        for k, ref in hdr_cells.items():
            if header.get(k):
                ncol ={'B8': 7, 'I8': 3, 'L8': 4, 'P8': 4, 'T8': 5, 'Y8': 4, 'AC8': 4, 'AG8': 6, 'AN8': 5}[ref]
                sh.set_fit(ref, header[k], ncol * 3.78 / 2.2, 1.75, red=False)
        ver = dict(g('version', {}))
        ver.setdefault('date', datetime.date.today().strftime('%Y.%m.%d'))
        for k, ref in (('rev', 'AT8'), ('date', 'AW8'), ('content', 'AZ8'), ('checker', 'BC8'), ('author', 'BF8')):
            if ver.get(k) or k == 'author':                   # 改定人没写就空着
                sh.set(ref, ver.get(k, ''))
        rec = g('receivers')
        if rec:
            for i, ref in enumerate(('AT14', 'AT15')):
                sh.set(ref, rec[i] if i < len(rec) else '')
        note = (g('page_notes', {}) or {}).get(str(p + 1)) or g('note')
        sh.set('B11', '【一：作业顺序及作业重点】' + (note or ''))
        sh.set('AT18', caution_text)
        sh.set_fit('E43', ng_text, 40 * 3.78 / 2.2, 2.6, red=False, h='left')
        sig = g('signers', {})
        sh.set('AT43', sig.get('author', ''))
        sh.set('AY43', sig.get('checker', '刘威'))
        sh.set('BD43', sig.get('approver', '伍德齐'))

        # 步骤区：先清掉模板在步骤区的合并格，再按内容重建
        keep = []
        for m in sh.merges():
            a = m.split(':')[0]
            c, r = split_ref(a)
            if 13 <= r <= 41 and GRID_COL0 <= c <= 44:
                continue
            keep.append(m)
        merges = keep
        drw = Drawing(tpl_drawing, geo)
        drels = []
        cw8 = 8 * 3.78 / 2.2          # 8 列宽格子 12 号字一行约多少字
        for bi, r0 in enumerate(BLOCK_ROWS):
            si = p * 3 + bi
            step = steps[si] if si < len(steps) else None
            name = ''
            if step:
                name = step['label']
                if step.get('name'):
                    name += '\n' + step['name']
            sh.set('B%d' % r0, name, st.derive(sh.cell_style('B%d' % r0), size=12, bold=True))
            cells = (step or {}).get('cells', [])
            pos = 0
            slots = []
            for cell in cells:
                sp = cell['span']
                slots.append((pos, sp, cell))
                pos += sp
            while pos < CELLS_PER_STEP:
                slots.append((pos, 1, {}))
                pos += 1
            for pos, sp, cell in slots:
                c0 = GRID_COL0 + pos * 8
                ncol = sp * 8
                L, R = n2col(c0), n2col(c0 + ncol - 1)
                half = ncol // 2
                M_ = n2col(c0 + half)
                # 说明行
                if cell.get('problem') or cell.get('effect'):
                    pr = cell.get('problem', '')
                    ef = cell.get('effect', '')
                    pr = pr if pr.startswith('问题') else '问题：' + pr
                    ef = ef if ef.startswith('影响') else '影响：' + ef
                    merges += ['%s%d:%s%d' % (L, r0 + 5, n2col(c0 + half - 1), r0 + 6),
                               '%s%d:%s%d' % (M_, r0 + 5, R, r0 + 6)]
                    sh.set_fit('%s%d' % (L, r0 + 5), pr, cw8 * sp / 2, 3)
                    sh.set_fit('%s%d' % (M_, r0 + 5), ef, cw8 * sp / 2, 3)
                else:
                    merges.append('%s%d:%s%d' % (L, r0 + 5, R, r0 + 6))
                    sh.set_fit('%s%d' % (L, r0 + 5), cell.get('caption', ''), cw8 * sp, 3)
                # 图片：每个照片区按张数排成几行几列，拉伸或裁边填满
                areas = photo_areas(cell)
                for a0, acol, images in areas:
                    ac = c0 + a0
                    merges.append('%s%d:%s%d' % (n2col(ac), r0, n2col(ac + acol - 1), r0 + 4))
                    if len(areas) > 1:            # 左右分开时，中间要有竖线
                        for rr in range(r0, r0 + 5):
                            for cc in range(ac, ac + acol):
                                sh.set('%s%d' % (n2col(cc), rr), '', sh.cell_style('E13'))
                    items = []
                    for im in images:
                        if isinstance(im, str):
                            im = {'file': im}
                        path = im['file'] if os.path.isabs(im['file']) else os.path.join(spec['_base'], im['file'])
                        if not os.path.exists(path):
                            lost.append('步骤%d 找不到 %s' % (step['no'], im['file']))
                            continue
                        try:
                            data, ext, pw, ph = load_image(path)
                        except ValueError as e:
                            lost.append('步骤%d 的 %s 读不了（%s），请转成 jpg 或 png' % (step['no'], im['file'], e))
                            continue
                        media_n += 1
                        mname = 'sop_img%d.%s' % (media_n, ext)
                        new_files['xl/media/' + mname] = data
                        rid = 'rIdS%d' % media_n
                        drels.append((rid, mname))
                        items.append((rid, pw, ph, im))
                    if items:
                        ax, ay = geo.x(ac), geo.y(r0)
                        aw, ah = geo.x(ac + acol) - ax, geo.y(r0 + 5) - ay
                        m = 0.035 * ah
                        for rid, (x, y, w, h), crop, im in layout(items, ax + m, ay + m, aw - 2 * m, ah - 2 * m):
                            drw.add_picture(rid, int(x), int(y), int(w), int(h), im, crop)
            # 确认事项行
            ci = 0
            for cf in (step or {}).get('confirm', []):
                span = cf['span']
                c0 = GRID_COL0 + ci * 8
                merges.append('%s%d:%s%d' % (n2col(c0), r0 + 7, n2col(c0 + span * 8 - 1), r0 + 8))
                sh.set_fit('%s%d' % (n2col(c0), r0 + 7), cf.get('text', ''), cw8 * span, 3)
                ci += span
            while ci < CELLS_PER_STEP:
                c0 = GRID_COL0 + ci * 8
                merges.append('%s%d:%s%d' % (n2col(c0), r0 + 7, n2col(c0 + 7), r0 + 8))
                sh.set('%s%d' % (n2col(c0), r0 + 7), '')
                ci += 1
        sh.set_merges(merges)

        n = p + 1
        new_files['xl/worksheets/sheet%d.xml' % n] = sh.xml.encode('utf-8')
        new_files['xl/worksheets/_rels/sheet%d.xml.rels' % n] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing%d.xml"/>'
            '</Relationships>' % n).encode('utf-8')
        new_files['xl/drawings/drawing%d.xml' % n] = drw.dump().encode('utf-8')
        extra = ''.join('<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                        'Target="../media/%s"/>' % (rid, mn) for rid, mn in drels)
        new_files['xl/drawings/_rels/drawing%d.xml.rels' % n] = tpl_drel.replace('</Relationships>', extra + '</Relationships>').encode('utf-8')
        sheets_meta.append(n)

    if lost:
        raise ValueError('没有生成，照片有问题：' + '；'.join(lost))

    # 工作簿、关系、内容类型
    wb = files['xl/workbook.xml'].decode('utf-8')
    sheets = ''.join('<sheet name="P%d" sheetId="%d" r:id="rIdP%d"/>' % (n, n, n) for n in sheets_meta)
    wb = re.sub(r'<sheets>.*?</sheets>', '<sheets>' + sheets + '</sheets>', wb, flags=re.S)
    dn = ''.join('<definedName name="_xlnm.Print_Area" localSheetId="%d">P%d!$A$1:$BI$44</definedName>' % (n - 1, n)
                 for n in sheets_meta)
    wb = re.sub(r'<definedNames>.*?</definedNames>', '<definedNames>' + dn + '</definedNames>', wb, flags=re.S)
    new_files['xl/workbook.xml'] = wb.encode('utf-8')
    rels = files['xl/_rels/workbook.xml.rels'].decode('utf-8')
    rels = re.sub(r'<Relationship [^>]*worksheets/sheet\d+\.xml"/>', '', rels)
    rels = rels.replace('</Relationships>', ''.join(
        '<Relationship Id="rIdP%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet%d.xml"/>' % (n, n) for n in sheets_meta) + '</Relationships>')
    new_files['xl/_rels/workbook.xml.rels'] = rels.encode('utf-8')
    ct = files['[Content_Types].xml'].decode('utf-8')
    ct = re.sub(r'<Override PartName="/xl/(?:worksheets/sheet|drawings/drawing)\d+\.xml"[^>]*/>', '', ct)
    adds = ''
    for ext, typ in (('jpeg', 'image/jpeg'), ('jpg', 'image/jpeg'), ('png', 'image/png')):
        if 'Extension="%s"' % ext not in ct:
            adds += '<Default Extension="%s" ContentType="%s"/>' % (ext, typ)
    for n in sheets_meta:
        adds += ('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                 '<Override PartName="/xl/drawings/drawing%d.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' % (n, n))
    ct = ct.replace('</Types>', adds + '</Types>')
    new_files['[Content_Types].xml'] = ct.encode('utf-8')
    app = files.get('docProps/app.xml', b'').decode('utf-8')
    if app:
        app = re.sub(r'<HeadingPairs>.*?</HeadingPairs>', '', app, flags=re.S)
        app = re.sub(r'<TitlesOfParts>.*?</TitlesOfParts>', '', app, flags=re.S)
        new_files['docProps/app.xml'] = app.encode('utf-8')
    new_files['xl/styles.xml'] = st.dump().encode('utf-8')
    new_files['xl/sharedStrings.xml'] = ss.dump().encode('utf-8')

    order = ['[Content_Types].xml'] + sorted(k for k in new_files if k != '[Content_Types].xml')
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for k in order:
            z.writestr(k, new_files[k])
    return pages


KNOWN = {
    '最外层': 'title product header version note page_notes cautions ng_handling steps receivers signers',
    'header': 'equipment control_value control_method process special special_mark startup_check instrument material',
    '步骤': 'name label cells confirm allow_extra',
    '格子': 'images effect_images caption problem effect span',
    '图片': 'file mark cross boxes labels arrows crop focus',
}


def check(spec):
    """生成前自查。会让成品缺内容或排不了版的直接停下；其余只提醒。返回【待确认】项。"""
    stop = []

    def keys(where, d, at):
        for k in d:
            if k not in KNOWN[where].split() and not k.startswith('_'):
                warn('%s里的“%s”脚本不认识，没起作用，检查是不是写错了' % (at, k))

    todo = []
    keys('最外层', spec, '最外层')
    keys('header', spec.get('header') or {}, 'header ')
    for i, s in enumerate(spec.get('steps', []), 1):
        at = '步骤%d ' % i
        keys('步骤', s, at)
        blob = json.dumps(s, ensure_ascii=False)
        todo += ['步骤%d：%s' % (i, t) for t in re.findall(r'【待确认[^】]*】', blob)]
        if not s.get('cells'):
            stop.append('步骤%d 没有任何内容' % i)
        pos, starts, bad = 0, {}, []
        for c in s.get('cells', []):
            keys('格子', c, at)
            if int(c.get('span', 1)) > CELLS_PER_STEP:
                stop.append('步骤%d 有一格写了横跨 %s 格，一行最多 5 格' % (i, c['span']))
            if bool(c.get('problem')) != bool(c.get('effect')):
                warn('步骤%d 有一格的“问题”和“影响”没有成对写' % i)
            if not (c.get('caption') or c.get('problem') or c.get('effect')):
                warn('步骤%d 有一格没写说明' % i)
            if not c.get('images'):
                warn('步骤%d 有一格没有图片' % i)
            if c.get('effect_images') and not c.get('effect'):
                warn('步骤%d 有一格放了影响的照片（effect_images），但没写“影响”' % i)
            ims = [im for im in c.get('images', []) + c.get('effect_images', []) if isinstance(im, dict)]
            for im in ims:
                keys('图片', im, at)
                cr = im.get('crop')
                if cr and (len(cr) != 4 or min(cr) < 0 or cr[0] + cr[2] > 0.9 or cr[1] + cr[3] > 0.9):
                    stop.append('步骤%d 的 %s 裁剪写错了：要写 [左, 上, 右, 下] 四个比例，左加右、上加下都不能超过 0.9' % (i, im.get('file', '')))
                nums = [v for b in im.get('boxes', []) + im.get('arrows', []) for v in b] + list(im.get('cross', []))
                nums += [lb[k] for lb in im.get('labels', []) if isinstance(lb, dict) for k in ('x', 'y') if k in lb]
                if any(v < 0 or v > 1 for v in nums):
                    warn('步骤%d 的 %s 标注坐标不在 0～1 之间，要写成占照片宽高的比例' % (i, im.get('file', '')))
            starts[pos] = max(1, int(c.get('span', 1)))
            if c.get('problem') or any(im.get('mark') == 'ng' for im in ims):
                bad.append(pos)
            pos += starts[pos]
        covered, ci = set(), 0
        confirms = s.get('confirm', [])
        for cf in [confirms] if isinstance(confirms, str) else confirms:
            cf = {'text': cf} if isinstance(cf, str) else cf
            span = max(1, int(cf.get('span', starts.get(ci, 1))))
            if cf.get('text'):
                covered.update(range(ci, ci + span))
            ci += span
        for b, sp in starts.items():
            if not covered.intersection(range(b, b + sp)):
                warn('步骤%d 第 %d 格%s，下面没有对应的确认事项' % (i, b + 1, '是错误示范' if b in bad else ''))
        if ci > pos:
            warn('步骤%d 的确认事项有 %d 格，比上面的图片多，检查上下有没有对齐' % (i, ci))
    if stop:
        raise ValueError('没有生成：' + '；'.join(stop))
    blob = json.dumps({k: v for k, v in spec.items() if k != 'steps'}, ensure_ascii=False)
    todo += re.findall(r'【待确认[^】]*】', blob)
    if not spec.get('product'):
        todo.append('【待确认：适用产品】')
    if not spec.get('title', '').endswith('作业指导书'):
        warn('标题建议以“作业指导书”结尾')
    return todo


def preview(spec, out, template):
    """把每个步骤的照片和标注画成一张长图，位置和 Excel 里一样。"""
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        sys.exit('预览需要 Pillow：先运行 pip install pillow')
    with zipfile.ZipFile(template) as z:
        geo = Geometry(z.read('xl/worksheets/sheet1.xml').decode('utf-8'))
    k = 1 / 6000                                         # EMU → 像素
    x0, y0 = geo.x(GRID_COL0), geo.y(BLOCK_ROWS[0])
    cw, ch = geo.x(GRID_COL0 + 8) - x0, geo.y(BLOCK_ROWS[0] + 5) - y0
    font = None
    for fn in ('msyhbd.ttc', 'msyh.ttc', 'simsun.ttc', 'simhei.ttf', 'NotoSansCJK-Bold.ttc', 'PingFang.ttc'):
        try:
            font = ImageFont.truetype(fn, int(12 * EMU_PER_PT * k))
            break
        except OSError:
            pass
    font = font or ImageFont.load_default()
    W, H, top = int(cw * k), int(ch * k), 32
    steps = expand(spec['steps'])
    im_all = Image.new('RGB', (W * CELLS_PER_STEP + 1, (H + top) * len(steps) + 1), 'white')
    d = ImageDraw.Draw(im_all, 'RGBA')
    for si, step in enumerate(steps):
        oy = si * (H + top)
        d.text((6, oy + 4), step['label'] + ' ' + step['name'], fill='black', font=font)
        pos = 0
        for cell in step.get('cells', []):
            sp = cell['span']
            for a0, acol, images in photo_areas(cell):
                px, aw = pos * W + W * a0 // 8, cw * acol / 8
                d.rectangle((px, oy + top, px + W * acol // 8, oy + top + H), outline='black')
                items = []
                for im in images:
                    im = {'file': im} if isinstance(im, str) else im
                    try:
                        data, _, pw, ph = load_image(os.path.join(spec['_base'], im['file']))
                        items.append((data, pw, ph, im))
                    except (OSError, ValueError) as e:
                        warn('%s 读不了：%s' % (im['file'], e))
                m = 0.035 * ch
                for data, (x, y, w, h), crop, im in layout(items, m, m, aw - 2 * m, ch - 2 * m) if items else []:
                    P = lambda vx, vy: (px + vx * k, oy + top + vy * k)
                    pic = Image.open(io.BytesIO(data))
                    pw, ph = pic.size
                    pic = pic.crop((int(pw * crop[0]), int(ph * crop[1]), int(pw * (1 - crop[2])), int(ph * (1 - crop[3]))))
                    im_all.paste(pic.resize((max(1, int(w * k)), max(1, int(h * k)))), tuple(map(int, P(x, y))))
                    for kind, *v in place_marks(im, crop, x, y, w, h):
                        if kind == 'box':
                            d.rectangle(P(v[0], v[1]) + P(v[0] + v[2], v[1] + v[3]), outline='red', width=5)
                        elif kind == 'arrow':
                            (ax, ay), (bx, by) = P(v[0], v[1]), P(v[2], v[3])
                            t = math.atan2(by - ay, bx - ax)
                            d.line((ax, ay, bx, by), fill='red', width=5)
                            d.polygon([(bx, by)] + [(bx - 20 * math.cos(t + s), by - 20 * math.sin(t + s)) for s in (0.45, -0.45)], fill='red')
                        elif kind == 'cross':
                            (ax, ay), (bx, by) = P(v[0] + v[2] * .2, v[1] + v[2] * .2), P(v[0] + v[2] * .8, v[1] + v[2] * .8)
                            d.line((ax, ay, bx, by), fill='red', width=14)
                            d.line((ax, by, bx, ay), fill='red', width=14)
                        else:
                            c = P(v[1], v[2])
                            d.rectangle(d.textbbox(c, v[0], font=font, anchor='mm'), fill=(255, 255, 255, 178))
                            d.text(c, v[0], fill='red', font=font, anchor='mm')
            pos += sp
    im_all.save(out)


def main():
    for f in (sys.stdout, sys.stderr):
        if hasattr(f, 'reconfigure'):
            f.reconfigure(errors='replace')              # 控制台显示不了的字用 ? 代替，不要因此中断
    args = [a for a in sys.argv[1:] if a != '--preview']
    if len(args) < 2:
        print(__doc__)
        sys.exit(1)
    spec_path, out = args[:2]
    template = args[2] if len(args) > 2 else DEFAULT_TEMPLATE
    with open(spec_path, encoding='utf-8-sig') as f:
        try:
            spec = json.load(f)
        except json.JSONDecodeError as e:
            sys.exit('内容文件格式不对：第 %d 行第 %d 列附近（%s）' % (e.lineno, e.colno, e.msg))
    spec['_base'] = os.path.dirname(os.path.abspath(spec_path))
    try:
        todo = check(spec)
    except ValueError as e:
        sys.exit(str(e))
    if '--preview' in sys.argv:
        try:
            preview(spec, out, template)
        except ValueError as e:
            sys.exit(str(e))
        print('预览图：%s' % out)
    else:
        try:
            pages = build(spec, out, template)
        except ValueError as e:
            sys.exit(str(e))
        except PermissionError:
            sys.exit('写不进 %s：多半是正在 WPS 里打开着，关掉它或换个文件名再生成' % out)
        print('已生成：%s（共 %d 页，%d 个步骤）' % (out, pages, len(spec['steps'])))
    for w in dict.fromkeys(WARN):
        print('提醒：' + w)
    for t in todo:
        print('待确认：' + t)


if __name__ == '__main__':
    main()
