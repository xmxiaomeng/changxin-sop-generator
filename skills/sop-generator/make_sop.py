# -*- coding: utf-8 -*-
"""按“新版SOP模版”生成作业指导书（xlsx）。

用法：  python make_sop.py 内容.json 输出.xlsx [模板.xlsx]
只用 Python 自带库；装了 Pillow 会自动摆正手机照片方向并压缩。
做法：复制模板里那一页（行高、列宽、合并格、logo、防护用品图都原样保留），
每 3 个步骤一页，往格子里填字、往图区放照片和红框/红叉/红字标注。
"""
import sys, os, json, re, zipfile, io, math, struct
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
    """返回 (字节, 扩展名, 宽, 高)。有 Pillow 就摆正方向、缩到长边 1600 像素。"""
    with open(path, 'rb') as f:
        data = f.read()
    try:
        from PIL import Image, ImageOps
        im = Image.open(io.BytesIO(data))
        im = ImageOps.exif_transpose(im).convert('RGB')
        im.thumbnail((1600, 1600))
        buf = io.BytesIO()
        im.save(buf, 'JPEG', quality=85)
        return buf.getvalue(), 'jpeg', im.size[0], im.size[1]
    except ImportError:
        if not getattr(load_image, 'warned', False):
            warn('电脑上没有 Pillow：照片没压缩，手机竖拍的照片可能是横着的，请打开检查')
            load_image.warned = True
    ext = 'png' if data[:4] == b'\x89PNG' else 'jpeg'
    w, h = image_size(data)
    return data, ext, w, h


MAX_CROP = 0.22   # 自动裁剪时每个方向最多裁掉原图的 22%，避免裁掉要点


def _auto_crop(pw, ph, cw, ch, focus):
    """把图裁成接近格子比例；focus 是要保留的中心（原图比例）。返回 (左,上,右,下)。"""
    ia, ca = pw / ph, cw / ch
    fx, fy = focus
    if ia > ca:                                   # 图太宽，左右裁
        cut = min(1 - ca / ia, MAX_CROP * 2)
        l = min(max(fx - (1 - cut) / 2, 0), cut)
        return (l, 0, cut - l, 0)
    cut = min(1 - ia / ca, MAX_CROP * 2)          # 图太高，上下裁
    t = min(max(fy - (1 - cut) / 2, 0), cut)
    return (0, t, 0, cut - t)


def layout(items, bx, by, bw, bh):
    """items=[(rid, 宽, 高, 设置)]；在框 (bx,by,bw,bh) 里排版。
    依次试 1×n、2×…… 各种行列数，每张图按需要裁边，选总显示面积最大的方案。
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
            if c is False or n == 1 and c is None:
                crop = (0, 0, 0, 0)
            elif c:
                crop = tuple(c)
            else:
                crop = _auto_crop(pw, ph, cw, ch, im.get('focus', (0.5, 0.5)))
            vw, vh = pw * (1 - crop[0] - crop[2]), ph * (1 - crop[1] - crop[3])
            sc = min(cw / vw, ch / vh)
            w, h = vw * sc, vh * sc
            area += w * h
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
        cl, ct, cr, cb = crop
        kw, kh = 1 - cl - cr, 1 - ct - cb
        X = lambda f: x + (f - cl) / kw * w
        Y = lambda f: y + (f - ct) / kh * h
        src = ('<a:srcRect l="%d" t="%d" r="%d" b="%d"/>' % tuple(round(v * 100000) for v in crop)
               if any(crop) else '')
        kids = []
        pid = self._id()
        kids.append('<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="%d" name="图片 %d"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/>'
                    '</xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="%s"/>%s<a:stretch><a:fillRect/></a:stretch>'
                    '</xdr:blipFill><xdr:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
                    % (pid, pid, rid, src, self._xfrm(x, y, w, h)))
        for b in img.get('boxes', []):
            bx, by, bw, bh = b
            x1, y1 = max(X(bx), x), max(Y(by), y)             # 红框裁到图片范围内
            x2, y2 = min(X(bx + bw), x + w), min(Y(by + bh), y + h)
            if x2 - x1 > w * 0.03 and y2 - y1 > h * 0.03:
                kids.append(self._shape('rect', x1, y1, x2 - x1, y2 - y1, line=(28575, RED)))
        for a in img.get('arrows', []):                   # [起点x, 起点y, 终点x, 终点y]，箭头指向终点
            x1, y1, x2, y2 = X(a[0]), Y(a[1]), X(a[2]), Y(a[3])
            kids.append(self._arrow(x1, y1, x2, y2))
        if img.get('mark') == 'ng':
            s = min(w, h) * 0.32
            cx, cy = img.get('cross', [0.82, 0.2])
            px = min(max(X(cx), x + s / 2), x + w - s / 2)     # 裁剪后也保证红叉在图内
            py = min(max(Y(cy), y + s / 2), y + h - s / 2)
            kids.append(self._shape('mathMultiply', px - s / 2, py - s / 2, s, s, fill=RED))
        for lb in img.get('labels', []):
            tw = text_units(lb['text']) * 12 * EMU_PER_PT * 1.05 + 4 * EMU_PER_PT
            lx = X(lb.get('x', 0.5))
            lx = x + w / 2 if tw >= w else min(max(lx, x + tw / 2), x + w - tw / 2)   # 整条字留在图内
            ly = min(max(Y(lb.get('y', 0.88)), y + 0.08 * h), y + 0.92 * h)
            kids.append(self._text(lb['text'], lx, ly))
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
def build(spec, out_path, template):
    zin = zipfile.ZipFile(template)
    files = {n: zin.read(n) for n in zin.namelist() if not n.endswith('/')}
    st = Styles(files['xl/styles.xml'].decode('utf-8'))
    ss = Strings(files['xl/sharedStrings.xml'].decode('utf-8'))
    tpl_sheet = files['xl/worksheets/sheet1.xml'].decode('utf-8')
    tpl_drawing = files['xl/drawings/drawing1.xml'].decode('utf-8')
    tpl_drel = files['xl/drawings/_rels/drawing1.xml.rels'].decode('utf-8')
    geo = Geometry(tpl_sheet)

    steps = spec['steps']
    if not steps:
        raise ValueError('没有步骤')
    pages = math.ceil(len(steps) / 3)
    g = lambda k, d='': spec.get(k, d)
    header = g('header', {})
    cautions = g('cautions', [])
    caution_text = '\n'.join('%d.%s' % (i + 1, re.sub(r'^\s*\d+[.、．]\s*', '', c)) for i, c in enumerate(cautions))
    if text_units(caution_text) > 650:
        warn('右侧注意事项约 %d 字，可能和防护用品图重叠，建议精简到 8 条以内' % text_units(caution_text))
    ng = g('ng_handling', [])
    ng_text = '\n'.join('%d.%s' % (i + 1, re.sub(r'^\s*\d+[.、．]\s*', '', c)) for i, c in enumerate(ng))

    new_files = {k: v for k, v in files.items()
                 if not k.startswith(('xl/worksheets/', 'xl/drawings/'))}
    media_n = 0
    sheets_meta = []

    for p in range(pages):
        sh = Sheet(tpl_sheet, st, ss)
        if p > 0:
            sh.xml = sh.xml.replace('tabSelected="1" ', '')
        # 表头
        sh.set('F4', g('title'))
        sh.set('AD5', '适用产品：  ' + g('product', '通用'))
        sh.set('AN5', '页码：  P%d/%d' % (p + 1, pages))
        hdr_cells = {'equipment': 'B8', 'control_value': 'I8', 'control_method': 'L8', 'process': 'P8',
                     'special': 'T8', 'special_mark': 'Y8', 'startup_check': 'AC8', 'instrument': 'AG8',
                     'material': 'AN8'}
        for k, ref in hdr_cells.items():
            if header.get(k):
                ncol ={'B8': 7, 'I8': 3, 'L8': 4, 'P8': 4, 'T8': 5, 'Y8': 4, 'AC8': 4, 'AG8': 6, 'AN8': 5}[ref]
                sh.set_fit(ref, header[k], ncol * 3.78 / 2.2, 1.75, red=False)
        ver = g('version', {})
        for k, ref in (('rev', 'AT8'), ('date', 'AW8'), ('content', 'AZ8'), ('checker', 'BC8'), ('author', 'BF8')):
            if ver.get(k):
                sh.set(ref, ver[k])
        rec = g('receivers')
        if rec:
            for i, ref in enumerate(('AT14', 'AT15')):
                sh.set(ref, rec[i] if i < len(rec) else '')
        note = (g('page_notes', {}) or {}).get(str(p + 1)) or g('note')
        sh.set('B11', '【一：作业顺序及作业重点】' + (note or ''))
        sh.set('AT18', caution_text)
        sh.set_fit('E43', ng_text, 40 * 3.78 / 2.2, 2.6, red=False, h='left')
        sig = g('signers', {})
        sh.set('AT43', sig.get('author', '周彤越'))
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
                name = step.get('label') or '步骤%d' % (si + 1)
                if step.get('name'):
                    name += '\n' + step['name']
            sh.set('B%d' % r0, name, st.derive(sh.cell_style('B%d' % r0), size=12, bold=True))
            cells = (step or {}).get('cells', [])
            used = sum(max(1, int(c.get('span', 1))) for c in cells)
            if used > CELLS_PER_STEP:
                warn('步骤%d 的格子共占 %d 格，超过 5 格，多的没放' % (si + 1, used))
            pos = 0
            slots = []
            for cell in cells:
                sp = max(1, int(cell.get('span', 1)))
                if pos + sp > CELLS_PER_STEP:
                    break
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
                merges.append('%s%d:%s%d' % (L, r0, R, r0 + 4))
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
                # 图片：按张数和框的形状排成几行几列，必要时裁掉边缘，让每张图尽量大
                items = []
                for im in cell.get('images', []):
                    if isinstance(im, str):
                        im = {'file': im}
                    path = im['file'] if os.path.isabs(im['file']) else os.path.join(spec['_base'], im['file'])
                    if not os.path.exists(path):
                        warn('找不到图片 %s（步骤%d）' % (im['file'], si + 1))
                        continue
                    data, ext, pw, ph = load_image(path)
                    media_n += 1
                    mname = 'sop_img%d.%s' % (media_n, ext)
                    new_files['xl/media/' + mname] = data
                    rid = 'rIdS%d' % media_n
                    drels.append((rid, mname))
                    items.append((rid, pw, ph, im))
                if items:
                    ax, ay = geo.x(c0), geo.y(r0)
                    aw, ah = geo.x(c0 + ncol) - ax, geo.y(r0 + 5) - ay
                    m = 0.035 * ah
                    for rid, (x, y, w, h), crop, im in layout(items, ax + m, ay + m, aw - 2 * m, ah - 2 * m):
                        drw.add_picture(rid, int(x), int(y), int(w), int(h), im, crop)
            # 确认事项行
            confirms = (step or {}).get('confirm', [])
            if isinstance(confirms, str):
                confirms = [confirms]
            ci = 0
            for cf in confirms:
                if isinstance(cf, str):
                    cf = {'text': cf}
                span = max(1, int(cf.get('span', 1)))
                if ci + span > CELLS_PER_STEP:
                    warn('步骤%d 的确认事项超出 5 格，多的没放' % (si + 1))
                    break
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


def check(spec):
    """生成前自查：数值不要编、待确认项列出来、步骤名和格数合理。"""
    todo = []
    for i, s in enumerate(spec.get('steps', []), 1):
        blob = json.dumps(s, ensure_ascii=False)
        todo += ['步骤%d：%s' % (i, t) for t in re.findall(r'【待确认[^】]*】', blob)]
        if not s.get('cells'):
            warn('步骤%d 没有图片和说明' % i)
        for c in s.get('cells', []):
            if not c.get('images'):
                warn('步骤%d 有一格没有图片' % i)
    blob = json.dumps({k: v for k, v in spec.items() if k != 'steps'}, ensure_ascii=False)
    todo += re.findall(r'【待确认[^】]*】', blob)
    if not spec.get('title', '').endswith('作业指导书'):
        warn('标题建议以“作业指导书”结尾')
    return todo


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    spec_path, out = sys.argv[1], sys.argv[2]
    template = sys.argv[3] if len(sys.argv) > 3 else DEFAULT_TEMPLATE
    with open(spec_path, encoding='utf-8') as f:
        spec = json.load(f)
    spec['_base'] = os.path.dirname(os.path.abspath(spec_path))
    todo = check(spec)
    pages = build(spec, out, template)
    print('已生成：%s（共 %d 页，%d 个步骤）' % (out, pages, len(spec['steps'])))
    for w in dict.fromkeys(WARN):
        print('提醒：' + w)
    for t in todo:
        print('待确认：' + t)


if __name__ == '__main__':
    main()
