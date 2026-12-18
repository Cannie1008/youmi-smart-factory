#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
悠米一下·证明材料处理脚本（智能工厂）  v2.1
把资料文件夹里的 PDF（含扫描件）、Word 里的图片、照片，整理成"带图片的附件"。本脚本不删除任何文件、不联网。

  python evidence.py check
      查看这台电脑能用哪种图片处理方式。
  python evidence.py scan 资料文件夹 [--ws 悠米工作区] [--per 20]
      清点资料：每个文件一行；PDF 每20页拼一张缩略图（左上角红字是页码）；Word、Excel、文字版PDF 提取文字。
      结果：悠米工作区/数据/资料清单.md、数据/预览/、数据/文本/
  python evidence.py pages 文件或编号 页码 [--ws 悠米工作区] [--dpi 110] [--clip x0,y0,x1,y1]
      把某几页（或某张图、Word里第几张图）单独放大，看清细节。页码如 5、5,47、64-65。
  python evidence.py build 佐证清单.md [--folder 资料文件夹] [--dpi 200] [--quality 88] [--only A1,C1] [--pdf]
      按佐证清单生成证明材料图片（悠米工作区/图片库/）和：
        输出/附件4_证明材料.md   ← 在附件材料.md里用 <!-- 插入: 附件4_证明材料.md --> 插入后转Word
        数据/佐证核对表.md、数据/预览/核对图_01.jpg…（核对用）
      加 --pdf 顺带为每份材料生成一个PDF（输出/佐证PDF/，用于平台逐项上传）。
  python evidence.py pdf 悠米工作区 [--max-mb 10]
      单独生成（或重新生成）按编号的PDF。
  python evidence.py audit 悠米工作区
      查漏：找出还没用上的资料页、"待补充"项可能在哪份资料里、已建场景缺哪些证据，写入 数据/查漏报告.md。
  python evidence.py video 视频文件或文件夹 [--max-min 8] [--max-mb 200] [--formats mp4,avi,mov,mkv,rmvb] [--name 企业名称-智能工厂名称] [--ws 悠米工作区]
      检查申报视频的时长、大小、格式、分辨率和命名（规格以当年当地通知为准）。

处理规则：PDF一律整页渲染（保留脱敏遮挡），默认200dpi；扫描页自动裁掉多余白边；没有彩色内容的页存为灰度（更清晰、更小）；
横向页在Word里用横版页面；照片自动转正。
"""
import argparse
import io
import json
import math
import os
import re
import struct
import sys
import tempfile
import time
import xml.etree.ElementTree as ET
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import md2docx  # noqa: E402

IMG_EXT = ('.jpg', '.jpeg', '.png', '.bmp', '.gif', '.tif', '.tiff', '.webp', '.heic', '.heif', '.jfif')
SKIP_DIRS = ('悠米工作区', '__MACOSX', '$RECYCLE.BIN', 'System Volume Information')
W_NS = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
A_NS = '{http://schemas.openxmlformats.org/drawingml/2006/main}'


def say(*a):
    try:
        print(*a)
        sys.stdout.flush()
    except (BrokenPipeError, OSError):
        pass


# ============================================================ 后端
class Backend(object):
    name = 'basic'
    can_pdf = False
    can_resize = False
    can_sheet = False
    note = ''

    def info(self):
        return '%s（PDF：%s；压缩/旋转：%s；缩略图：%s）%s' % (
            self.name, '能' if self.can_pdf else '不能', '能' if self.can_resize else '不能',
            '能' if self.can_sheet else '不能', self.note)

    def analyze(self, path, pno):
        return None, 1.0, None


def content_from_rows(get_px, w, h, step=2):
    """扫描小图：返回 (内容框比例 x0,y0,x1,y1 或 None, 彩色像素比例)。get_px(x,y)->(r,g,b)"""
    x0, y0, x1, y1 = w, h, -1, -1
    colored = total = 0
    for y in range(0, h, step):
        for x in range(0, w, step):
            r, g, b = get_px(x, y)
            total += 1
            mn, mx = min(r, g, b), max(r, g, b)
            if mn < 232:
                if x < x0:
                    x0 = x
                if x > x1:
                    x1 = x
                if y < y0:
                    y0 = y
                if y > y1:
                    y1 = y
            if mx - mn > 60 and mx > 80:
                colored += 1
    if x1 < 0:
        return None, 0.0
    return (x0 / float(w), y0 / float(h), min(1.0, (x1 + step) / float(w)), min(1.0, (y1 + step) / float(h))), colored / float(max(total, 1))


def trim_box(box, pad=0.015):
    """内容框加一点留白；白边太少或页面几乎空白时不裁。"""
    if not box:
        return None
    x0, y0, x1, y1 = box
    if (x1 - x0) * (y1 - y0) < 0.02:
        return None
    nb = (max(0.0, x0 - pad), max(0.0, y0 - pad), min(1.0, x1 + pad), min(1.0, y1 + pad))
    if nb[0] < 0.03 and nb[1] < 0.03 and nb[2] > 0.97 and nb[3] > 0.97:
        return None
    return nb


class MuBackend(Backend):
    name = 'PyMuPDF'
    can_pdf = can_resize = can_sheet = True

    def __init__(self, m):
        self.m = m
        self.docs = {}
        self.cw_sign = 1
        self.exif_auto = True
        ver = getattr(m, 'VersionBind', '') or getattr(m, '__version__', '')
        self.note = ' 版本 %s' % ver if ver else ''
        self._calibrate()

    def _calibrate(self):
        m = self.m
        try:
            d = m.open()
            pg = d.new_page(width=20, height=10)
            pg.draw_rect(m.Rect(0, 0, 10, 10), color=(0, 0, 0), fill=(0, 0, 0))
            pix = pg.get_pixmap(matrix=m.Matrix(1, 1).prerotate(90), alpha=False)
            top = sum(pix.pixel(pix.width // 2, 1)[:3])
            bot = sum(pix.pixel(pix.width // 2, pix.height - 2)[:3])
            self.cw_sign = 1 if top < bot else -1
        except Exception as ex:
            self.note += '（旋转方向校准失败：%s，按默认处理）' % ex
        try:
            p2 = m.Pixmap(m.csRGB, m.IRect(0, 0, 40, 20), False)
            p2.clear_with(200)
            jpg = inject_exif(p2.tobytes('jpeg'), 6)
            fd, tmp = tempfile.mkstemp(suffix='.jpg')
            os.close(fd)
            with open(tmp, 'wb') as f:
                f.write(jpg)
            d = m.open(tmp)
            r = d[0].rect
            self.exif_auto = r.width < r.height
            d.close()
        except Exception:
            self.exif_auto = True

    def _doc(self, path):
        d = self.docs.get(path)
        if d is None:
            d = self.m.open(path)
            if getattr(d, 'needs_pass', False):
                raise RuntimeError('PDF有密码，请先用WPS或Acrobat去掉密码（另存一份）')
            self.docs[path] = d
        return d

    def pdf_count(self, path):
        return self._doc(path).page_count

    def pdf_text(self, path, pno):
        try:
            return self._doc(path)[pno].get_text() or ''
        except Exception:
            return ''


    def analyze(self, path, pno):
        try:
            pg = self._doc(path)[pno]
            r = pg.rect
            z = 360.0 / max(r.width, r.height, 1)
            pix = pg.get_pixmap(matrix=self.m.Matrix(z, z), alpha=False)
            s, n, st = pix.samples, pix.n, pix.stride

            def px(x, y):
                i = y * st + x * n
                return (s[i], s[i + 1], s[i + 2]) if n >= 3 else (s[i], s[i], s[i])
            box, col = content_from_rows(px, pix.width, pix.height)
            return box, col, (pix.width, pix.height)
        except Exception:
            return None, 1.0, None

    def render(self, path, pno, dpi, rotate=0, clip=None, gray=False):
        m = self.m
        pg = self._doc(path)[pno]
        z = dpi / 72.0
        mat = m.Matrix(z, z)
        if rotate:
            mat = mat.prerotate(self.cw_sign * rotate)
        kw = {'matrix': mat, 'alpha': False}
        if gray:
            kw['colorspace'] = m.csGRAY
        if clip:
            r = pg.rect
            kw['clip'] = m.Rect(r.x0 + r.width * clip[0], r.y0 + r.height * clip[1],
                                r.x0 + r.width * clip[2], r.y0 + r.height * clip[3])
        return pg.get_pixmap(**kw)

    def load_image(self, path, max_px, rotate=0):
        m = self.m
        fmt, w0, h0, orient = md2docx.image_info(path)
        d = m.open(path)
        pg = d[0]
        r = pg.rect
        long_pt = max(r.width, r.height) or 1.0
        long_px = max(w0, h0) or long_pt
        z = min(max_px, long_px) / long_pt
        extra = 0
        if not self.exif_auto and orient in (3, 6, 8, 5, 7):
            extra = {3: 180, 6: 90, 8: 270, 5: 270, 7: 90}[orient]
        elif orient in (5, 6, 7, 8) and w0 and h0 and w0 != h0:
            if (r.width > r.height) == (w0 > h0):
                extra = {6: 90, 8: 270, 5: 270, 7: 90}[orient]
        mat = m.Matrix(z, z)
        deg = (extra + (rotate or 0)) % 360
        if deg:
            mat = mat.prerotate(self.cw_sign * deg)
        pix = pg.get_pixmap(matrix=mat, alpha=False)
        d.close()
        return pix

    def size(self, img):
        return img.width, img.height

    def encode(self, img, quality, doc=False):
        try:
            return img.tobytes('jpeg', jpg_quality=quality), 'jpg'
        except TypeError:
            try:
                return img.tobytes('jpeg'), 'jpg'
            except Exception:
                pass
        except Exception:
            pass
        return img.tobytes('png'), 'png'

    def sheet(self, cells, cols, cw, ch, label_h=24):
        m = self.m
        rows = int(math.ceil(len(cells) / float(cols)))
        d = m.open()
        pg = d.new_page(width=cols * cw, height=rows * (ch + label_h))
        pg.draw_rect(pg.rect, color=None, fill=(1, 1, 1))
        for k, (img, label) in enumerate(cells):
            x0 = (k % cols) * cw
            y0 = (k // cols) * (ch + label_h)
            r = m.Rect(x0 + 6, y0 + label_h, x0 + cw - 6, y0 + label_h + ch - 6)
            if img is not None:
                try:
                    pg.insert_image(r, pixmap=img, keep_proportion=True)
                except Exception:
                    pass
            pg.draw_rect(r, color=(0.7, 0.7, 0.7), width=0.6)
            pg.insert_text((x0 + 8, y0 + label_h - 6), label, fontsize=17, color=(0.85, 0, 0))
        return pg.get_pixmap(matrix=m.Matrix(1, 1), alpha=False)

    def thumb_page(self, path, pno, cw, ch):
        pg = self._doc(path)[pno]
        r = pg.rect
        z = min(cw / max(r.width, 1), ch / max(r.height, 1)) * 1.4
        return pg.get_pixmap(matrix=self.m.Matrix(z, z), alpha=False)

    def thumb_image(self, path, cw, ch):
        return self.load_image(path, int(max(cw, ch) * 1.4))


class PilBackend(Backend):
    name = 'Pillow'
    can_resize = can_sheet = True

    def __init__(self, Image, ImageOps, ImageDraw, ImageFont, ImageChops, pdfium=None):
        self.Image, self.ImageOps, self.ImageDraw, self.ImageFont, self.ImageChops = Image, ImageOps, ImageDraw, ImageFont, ImageChops
        self.pdfium = pdfium
        self.can_pdf = pdfium is not None
        self.docs = {}
        if not self.can_pdf:
            self.note = '（没有 pypdfium2，处理不了PDF）'

    def _doc(self, path):
        d = self.docs.get(path)
        if d is None:
            d = self.pdfium.PdfDocument(path)
            self.docs[path] = d
        return d

    def pdf_count(self, path):
        return len(self._doc(path))

    def pdf_text(self, path, pno):
        try:
            return self._doc(path)[pno].get_textpage().get_text_range() or ''
        except Exception:
            return ''


    def analyze(self, path, pno):
        try:
            pg = self._doc(path)[pno]
            w, h = pg.get_size()
            img = pg.render(scale=360.0 / max(w, h, 1)).to_pil().convert('RGB')
            g = img.convert('L').point(lambda v: 255 if v < 232 else 0)
            bb = g.getbbox()
            hsv = img.convert('HSV').split()
            sm = hsv[1].point(lambda v: 255 if v > 70 else 0)
            vm = hsv[2].point(lambda v: 255 if v > 80 else 0)
            col = self.ImageChops.multiply(sm, vm).histogram()[255] / float(img.size[0] * img.size[1])
            W, H = img.size
            if not bb:
                return None, col, (W, H)
            return (bb[0] / float(W), bb[1] / float(H), bb[2] / float(W), bb[3] / float(H)), col, (W, H)
        except Exception:
            return None, 1.0, None

    def render(self, path, pno, dpi, rotate=0, clip=None, gray=False):
        img = self._doc(path)[pno].render(scale=dpi / 72.0).to_pil().convert('RGB')
        if clip:
            w, h = img.size
            img = img.crop((int(w * clip[0]), int(h * clip[1]), int(w * clip[2]), int(h * clip[3])))
        if rotate:
            img = img.rotate(-rotate, expand=True)
        if gray:
            img = img.convert('L')
        return img

    def load_image(self, path, max_px, rotate=0):
        img = self.Image.open(path)
        img = self.ImageOps.exif_transpose(img)
        if img.mode in ('RGBA', 'LA', 'P'):
            img = img.convert('RGBA')
            bg = self.Image.new('RGB', img.size, (255, 255, 255))
            bg.paste(img, mask=img.split()[-1])
            img = bg
        else:
            img = img.convert('RGB')
        if max(img.size) > max_px:
            img.thumbnail((max_px, max_px), self.Image.LANCZOS)
        if rotate:
            img = img.rotate(-rotate, expand=True)
        return img

    def size(self, img):
        return img.size

    def encode(self, img, quality, doc=False):
        buf = io.BytesIO()
        kw = {'quality': quality, 'optimize': True}
        if doc and img.mode != 'L':
            kw['subsampling'] = 0
        img.save(buf, 'JPEG', **kw)
        return buf.getvalue(), 'jpg'

    def _font(self, size):
        for f in ('DejaVuSans-Bold.ttf', 'arialbd.ttf', 'arial.ttf', 'msyh.ttc', 'simhei.ttf'):
            try:
                return self.ImageFont.truetype(f, size)
            except Exception:
                continue
        try:
            return self.ImageFont.load_default(size=size)
        except TypeError:
            return self.ImageFont.load_default()

    def sheet(self, cells, cols, cw, ch, label_h=24):
        rows = int(math.ceil(len(cells) / float(cols)))
        S = self.Image.new('RGB', (cols * cw, rows * (ch + label_h)), (255, 255, 255))
        d = self.ImageDraw.Draw(S)
        f = self._font(18)
        for k, (img, label) in enumerate(cells):
            x0 = (k % cols) * cw
            y0 = (k // cols) * (ch + label_h)
            box = (x0 + 6, y0 + label_h, x0 + cw - 6, y0 + label_h + ch - 6)
            if img is not None:
                t = img.convert('RGB')
                t.thumbnail((box[2] - box[0], box[3] - box[1]))
                S.paste(t, (box[0] + (box[2] - box[0] - t.size[0]) // 2, box[1] + (box[3] - box[1] - t.size[1]) // 2))
            d.rectangle(box, outline=(180, 180, 180))
            d.text((x0 + 8, y0 + 2), label, fill=(210, 0, 0), font=f)
        return S

    def thumb_page(self, path, pno, cw, ch):
        w, h = self._doc(path)[pno].get_size()
        z = min(cw / max(w, 1), ch / max(h, 1)) * 1.4
        return self._doc(path)[pno].render(scale=z).to_pil().convert('RGB')

    def thumb_image(self, path, cw, ch):
        return self.load_image(path, int(max(cw, ch) * 1.4))


class BasicBackend(Backend):
    name = '纯标准库'
    note = '（只能原样使用JPG/PNG图片；处理不了PDF、压缩、旋转和缩略图）'

    def load_image(self, path, max_px, rotate=0):
        fmt, w, h, o = md2docx.image_info(path)
        if fmt is None:
            raise RuntimeError('只支持JPG/PNG图片')
        if rotate:
            raise RuntimeError('当前环境不能旋转图片')
        return ('file', path, w, h, fmt)

    def size(self, img):
        return img[2], img[3]

    def encode(self, img, quality, doc=False):
        with open(img[1], 'rb') as f:
            return f.read(), ('png' if img[4] == 'png' else 'jpg')


def get_backend():
    want = os.environ.get('YOUMI_BACKEND', '').lower()
    if want in ('', 'pymupdf', 'mupdf'):
        for modname in ('pymupdf', 'fitz'):
            try:
                import warnings
                warnings.filterwarnings('ignore')
                m = __import__(modname)
                if hasattr(m, 'open') and hasattr(m, 'Matrix'):
                    return MuBackend(m)
            except Exception:
                continue
    if want in ('', 'pil', 'pillow'):
        try:
            from PIL import Image, ImageOps, ImageDraw, ImageFont, ImageChops
            try:
                import pypdfium2 as pdfium
            except Exception:
                pdfium = None
            return PilBackend(Image, ImageOps, ImageDraw, ImageFont, ImageChops, pdfium)
        except Exception:
            pass
    return BasicBackend()


# ============================================================ 小工具
def inject_exif(jpg, orientation):
    tiff = (b'MM\x00\x2a' + struct.pack('>I', 8) + struct.pack('>H', 1)
            + struct.pack('>HHI', 0x0112, 3, 1) + struct.pack('>HH', orientation, 0) + struct.pack('>I', 0))
    app1 = b'Exif\x00\x00' + tiff
    return jpg[:2] + b'\xff\xe1' + struct.pack('>H', len(app1) + 2) + app1 + jpg[2:]


def natkey(s):
    m = re.match(r'^([A-Za-z]*)(\d*)(.*)$', str(s).strip())
    return (m.group(1).upper(), int(m.group(2)) if m.group(2) else 0, m.group(3))


def parse_pages(spec, n):
    s = str(spec or '').strip()
    if not s or s in ('全部', '所有', '整份', '全文', 'all', 'ALL', 'All'):
        return list(range(1, n + 1))
    s = re.sub(r'[第页pP\s]', '', s)
    s = s.replace('，', ',').replace('、', ',').replace('；', ',').replace(';', ',')
    s = re.sub(r'[~～—–－至到]', '-', s)
    pages = []
    for part in s.split(','):
        if not part:
            continue
        m = re.match(r'^(\d+)-(\d+)$', part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            pages += list(range(a, b + 1)) if a <= b else list(range(a, b - 1, -1))
        elif part.isdigit():
            pages.append(int(part))
        else:
            raise ValueError('页码看不懂：%s（示例：5 或 5,7 或 64-65 或 全部）' % spec)
    bad = [p for p in pages if p < 1 or p > n]
    if bad:
        raise ValueError('页码超出范围（这份文件共%d页）：%s' % (n, bad))
    return pages


def parse_rotate(s):
    t = str(s or '').strip()
    if not t:
        return 0
    if '逆' in t or '向左' in t or '左转' in t:
        m = re.search(r'\d+', t)
        return (360 - int(m.group(0))) % 360 if m else 270
    if '向右' in t or '右转' in t:
        m = re.search(r'\d+', t)
        return int(m.group(0)) % 360 if m else 90
    m = re.search(r'-?\d+', t)
    if not m:
        return 0
    v = int(m.group(0)) % 360
    return v if v in (0, 90, 180, 270) else 0


def safe_name(s, n=40):
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', '_', str(s)).strip(' ._')
    return s[:n] or '未命名'


def write_text(path, text):
    d = os.path.dirname(path)
    if d and not os.path.isdir(d):
        os.makedirs(d)
    with open(path, 'w', encoding='utf-8') as f:
        f.write(text)


def write_bytes(path, data):
    d = os.path.dirname(path)
    if d and not os.path.isdir(d):
        os.makedirs(d)
    with open(path, 'wb') as f:
        f.write(data)


def read_md_tables(path):
    with open(path, encoding='utf-8-sig') as f:
        L = f.read().replace('\r\n', '\n').split('\n')
    out, i = [], 0
    while i < len(L):
        t = L[i].strip()
        if '|' in t and i + 1 < len(L) and md2docx.is_sep(L[i + 1]):
            head = md2docx.split_row(t)
            rows = []
            i += 2
            while i < len(L) and L[i].strip() and '|' in L[i]:
                rows.append(md2docx.split_row(L[i]))
                i += 1
            out.append((head, rows))
            continue
        i += 1
    return out


def guess_ws(folder):
    return os.path.join(folder, '悠米工作区')


# ============================================================ Word / Excel（标准库）
def docx_text(path):
    z = zipfile.ZipFile(path)
    root = ET.fromstring(z.read('word/document.xml'))
    body = root.find(W_NS + 'body')
    lines = []

    def ptext(p):
        return ''.join(t.text or '' for t in p.iter(W_NS + 't'))
    for el in list(body) if body is not None else []:
        if el.tag == W_NS + 'p':
            s = ptext(el).strip()
            if s:
                lines.append(s)
        elif el.tag == W_NS + 'tbl':
            for tr in el.iter(W_NS + 'tr'):
                cells = [' '.join(ptext(p).strip() for p in tc.iter(W_NS + 'p')).strip() for tc in tr.findall(W_NS + 'tc')]
                if any(cells):
                    lines.append(' | '.join(cells))
            lines.append('')
    return '\n'.join(lines)


def docx_images(path):
    z = zipfile.ZipFile(path)
    rels = {}
    try:
        for r in ET.fromstring(z.read('word/_rels/document.xml.rels')):
            rels[r.get('Id')] = r.get('Target')
    except KeyError:
        pass
    root = ET.fromstring(z.read('word/document.xml'))
    seen, out = set(), []
    for el in root.iter():
        rid = el.get(R_NS + 'embed') if el.tag == A_NS + 'blip' else None
        if el.tag.endswith('}imagedata'):
            rid = el.get(R_NS + 'id')
        if not rid or rid not in rels:
            continue
        tgt = rels[rid]
        zp = os.path.normpath('word/' + tgt if not tgt.startswith('/') else tgt.lstrip('/')).replace('\\', '/')
        if zp in seen or zp not in z.namelist():
            continue
        seen.add(zp)
        out.append((len(out) + 1, zp))
    return out


def xlsx_text(path, max_rows=400):
    z = zipfile.ZipFile(path)
    ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    ss = []
    if 'xl/sharedStrings.xml' in z.namelist():
        for si in ET.fromstring(z.read('xl/sharedStrings.xml')).findall(ns + 'si'):
            ss.append(''.join(t.text or '' for t in si.iter(ns + 't')))
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    out = []
    for sh in wb.iter(ns + 'sheet'):
        tgt = rels.get(sh.get(R_NS + 'id'), '')
        zp = ('xl/' + tgt) if not tgt.startswith('/') else tgt.lstrip('/')
        if zp not in z.namelist():
            continue
        out.append('## 工作表：%s' % sh.get('name'))
        n = 0
        for row in ET.fromstring(z.read(zp)).iter(ns + 'row'):
            vals = []
            for c in row.findall(ns + 'c'):
                t, v = c.get('t'), c.find(ns + 'v')
                if t == 's' and v is not None:
                    try:
                        vals.append(ss[int(v.text)])
                    except Exception:
                        vals.append('')
                elif t == 'inlineStr':
                    vals.append(''.join(x.text or '' for x in c.iter(ns + 't')))
                else:
                    vals.append(v.text if v is not None and v.text else '')
            if any(x.strip() for x in vals):
                out.append('\t'.join(vals))
                n += 1
            if n >= max_rows:
                out.append('……（只显示前%d行）' % max_rows)
                break
        out.append('')
    return '\n'.join(out)


def docx_image_file(p, zp, ws):
    """把Word里的图片写到工作区临时文件夹（覆盖写，不删除）。"""
    tp = os.path.join(ws, '数据', '临时', '%s_%s' % (safe_name(os.path.splitext(os.path.basename(p))[0], 16), os.path.basename(zp)))
    write_bytes(tp, zipfile.ZipFile(p).read(zp))
    return tp


# ============================================================ scan
def cmd_scan(a, be):
    folder = os.path.abspath(a.folder)
    if not os.path.isdir(folder):
        say('错误：找不到资料文件夹：%s' % folder)
        return 2
    ws = os.path.abspath(a.ws) if a.ws else guess_ws(folder)
    prev, txtd = os.path.join(ws, '数据', '预览'), os.path.join(ws, '数据', '文本')
    for d in (prev, txtd):
        if not os.path.isdir(d):
            os.makedirs(d)
    files = []
    for root, dirs, names in os.walk(folder):
        dirs[:] = sorted([d for d in dirs if d not in SKIP_DIRS and not d.startswith('.')])
        for n in sorted(names):
            if n.startswith(('~$', '.')) or n.lower() in ('thumbs.db', 'desktop.ini'):
                continue
            files.append(os.path.join(root, n))
    t0 = time.time()
    meta, photos, old = [], [], {}
    jpath = os.path.join(ws, '数据', '资料清单.json')
    if os.path.isfile(jpath):
        try:
            for it in json.load(open(jpath, encoding='utf-8')).get('files', []):
                old[it['path']] = it
        except Exception:
            pass
    unfinished = False
    for k, p in enumerate(files, 1):
        rel = os.path.relpath(p, folder).replace('\\', '/')
        fid = 'F%02d' % k
        ext = os.path.splitext(p)[1].lower()
        size = os.path.getsize(p)
        sig = '%d|%d' % (size, int(os.path.getmtime(p)))
        it = {'id': fid, 'path': rel, 'size': size, 'sig': sig, 'type': '', 'pages': '', 'text': '', 'previews': [], 'note': ''}
        cached = old.get(rel)
        if cached and cached.get('sig') == sig and all(os.path.isfile(os.path.join(ws, x)) for x in cached.get('previews', [])):
            cached['id'] = fid
            meta.append(cached)
            if cached.get('type') == '图片':
                photos.append((fid, p))
            continue
        if time.time() - t0 > a.time:
            unfinished = True
            it['note'] = '（本次没来得及处理，请再运行一次）'
            meta.append(it)
            continue
        try:
            if ext == '.pdf':
                it['type'] = 'PDF'
                if not be.can_pdf:
                    it['note'] = '当前环境处理不了PDF（见 evidence.py check）'
                else:
                    n = be.pdf_count(p)
                    it['pages'] = n
                    tl = sum(len(be.pdf_text(p, i).strip()) for i in range(min(n, 3)))
                    it['text'] = '有文字层' if tl > 50 else '扫描件（无文字层，需要看图）'
                    if tl > 50:
                        write_text(os.path.join(txtd, fid + '.txt'),
                                   '\n'.join('=== 第%d页 ===\n%s' % (i + 1, be.pdf_text(p, i)) for i in range(min(n, 300))))
                        it['textfile'] = '数据/文本/%s.txt' % fid
                    if be.can_sheet:
                        for s in range(0, n, a.per):
                            cells = []
                            for i in range(s, min(n, s + a.per)):
                                try:
                                    cells.append((be.thumb_page(p, i, 300, 420), 'p%d' % (i + 1)))
                                except Exception:
                                    cells.append((None, 'p%d ?' % (i + 1)))
                            data, e2 = be.encode(be.sheet(cells, 5, 300, 420), 70)
                            name = '%s_第%03d-%03d页.%s' % (fid, s + 1, min(n, s + a.per), e2)
                            write_bytes(os.path.join(prev, name), data)
                            it['previews'].append('数据/预览/' + name)
            elif ext in IMG_EXT:
                it['type'] = '图片'
                fmt, w, h, o = md2docx.image_info(p)
                if fmt:
                    it['pages'] = '%dx%d' % (w, h)
                    if o not in (1, 0, None):
                        it['note'] = '照片带方向信息（处理时会自动转正）'
                    if max(w, h) < 1280:
                        it['note'] = (it['note'] + '；' if it['note'] else '') + '分辨率偏低（长边不足1280像素），放进附件会不清楚：系统画面请用电脑重新全屏截图，不要手机翻拍'
                elif ext in ('.heic', '.heif'):
                    it['note'] = 'HEIC格式读不了：请另存为JPG（苹果手机：设置→相机→格式→兼容性最佳）'
                photos.append((fid, p))
            elif ext == '.docx':
                it['type'] = 'Word'
                write_text(os.path.join(txtd, fid + '.txt'), docx_text(p))
                it['textfile'] = '数据/文本/%s.txt' % fid
                imgs = docx_images(p)
                it['pages'] = '内含图片%d张' % len(imgs)
                if imgs and be.can_sheet:
                    cells = []
                    for idx, zp in imgs[:60]:
                        try:
                            cells.append((be.thumb_image(docx_image_file(p, zp, ws), 300, 300), '%s-%d' % (fid, idx)))
                        except Exception:
                            cells.append((None, '%s-%d ?' % (fid, idx)))
                    data, e2 = be.encode(be.sheet(cells, 5, 300, 300), 70)
                    name = '%s_Word内图片.%s' % (fid, e2)
                    write_bytes(os.path.join(prev, name), data)
                    it['previews'].append('数据/预览/' + name)
            elif ext in ('.xlsx', '.xlsm'):
                it['type'] = 'Excel'
                write_text(os.path.join(txtd, fid + '.txt'), xlsx_text(p))
                it['textfile'] = '数据/文本/%s.txt' % fid
            elif ext in ('.doc', '.wps', '.xls', '.et', '.ppt', '.dps'):
                it['type'] = '旧格式'
                it['note'] = '请用Word/WPS打开后"另存为"docx、xlsx或PDF，再放回文件夹'
            elif ext == '.pptx':
                it['type'] = 'PPT'
                it['note'] = '请"另存为PDF"后再放回文件夹'
            elif ext in ('.zip', '.rar', '.7z'):
                it['type'] = '压缩包'
                it['note'] = '请先解压，把里面的文件放进资料文件夹'
            elif ext in ('.mp4', '.mov', '.avi', '.wmv', '.mkv', '.rmvb', '.flv', '.m4v'):
                it['type'] = '视频'
                vi = video_info(p)
                it['pages'] = vi.get('dur_txt', '')
                it['note'] = '申报视频请用 evidence.py video 检查时长、大小、格式和命名（K20）；附件里如需画面，请截取关键帧图片'
            elif ext in ('.txt', '.md', '.csv'):
                it['type'] = '文本'
            else:
                it['type'] = '其他'
                it['note'] = '不认识的文件类型'
        except Exception as ex:
            msg = str(ex)
            it['note'] = 'PDF有密码，请去掉密码另存一份' if 'assword' in msg or '密码' in msg else '打不开：%s' % msg
        meta.append(it)
    if photos and be.can_sheet:
        for s in range(0, len(photos), 20):
            cells = []
            for fid, p in photos[s:s + 20]:
                try:
                    cells.append((be.thumb_image(p, 300, 300), fid))
                except Exception:
                    cells.append((None, fid + ' ?'))
            data, e2 = be.encode(be.sheet(cells, 5, 300, 300), 70)
            name = '照片总览_%02d.%s' % (s // 20 + 1, e2)
            write_bytes(os.path.join(prev, name), data)
            for fid, _ in photos[s:s + 20]:
                for it in meta:
                    if it['id'] == fid and ('数据/预览/' + name) not in it['previews']:
                        it['previews'].append('数据/预览/' + name)
    with open(jpath, 'w', encoding='utf-8') as f:
        json.dump({'folder': folder, 'time': time.strftime('%Y-%m-%d %H:%M'), 'backend': be.name, 'files': meta}, f,
                  ensure_ascii=False, indent=1)
    md = ['# 资料清单（由 evidence.py scan 生成）', '',
          '资料文件夹：%s ｜ 生成时间：%s ｜ 处理方式：%s' % (folder, time.strftime('%Y-%m-%d %H:%M'), be.info()), '',
          '| 编号 | 文件 | 类型 | 大小 | 页数/尺寸 | 文字 | 预览图/文字稿 | 提醒 |', '|---|---|---|---|---|---|---|---|']
    for it in meta:
        pv = '；'.join(it.get('previews', []) + ([it['textfile']] if it.get('textfile') else []))
        md.append('| %s | %s | %s | %.1f MB | %s | %s | %s | %s |' % (
            it['id'], it['path'], it.get('type', ''), it['size'] / 1048576.0, it.get('pages', ''), it.get('text', ''), pv, it.get('note', '')))
    md += ['', '看图：打开"预览图"里的图片，每个小格左上角红字是页码（p5＝第5页）或照片编号。',
           '看清某一页：python evidence.py pages 编号 页码（例：pages F05 5,47）。',
           '登记证明材料：在 悠米工作区/佐证清单.md 写上"来源文件"（可写编号，如 F05）和"页码"。']
    write_text(os.path.join(ws, '数据', '资料清单.md'), '\n'.join(md))
    say('资料清点完成：共%d个文件，清单在 %s' % (len(meta), os.path.join(ws, '数据', '资料清单.md')))
    for it in meta:
        say('  %s  %s  [%s %s]%s' % (it['id'], it['path'], it.get('type', ''), it.get('pages', ''), ('  ⚠ ' + it['note']) if it.get('note') else ''))
    say('处理方式：' + be.info())
    if unfinished:
        say('未完成：文件较多，本次先处理到这里。请再运行一次同样的命令继续（已处理的会自动跳过）。')
        return 3
    return 0


# ============================================================ pages
def load_index(ws):
    p = os.path.join(ws, '数据', '资料清单.json')
    if os.path.isfile(p):
        try:
            return json.load(open(p, encoding='utf-8'))
        except Exception:
            return None
    return None


def resolve_src(src, folder, ws):
    s = str(src).strip().strip('"“”')
    if re.match(r'^F\d{2,3}$', s, re.I):
        idx = load_index(ws) if ws else None
        if idx:
            for it in idx.get('files', []):
                if it['id'].upper() == s.upper():
                    return os.path.join(idx.get('folder') or folder, it['path'].replace('/', os.sep))
        return None
    s = s.replace('\\', os.sep).replace('/', os.sep)
    for c in ([s] if os.path.isabs(s) else [os.path.join(folder, s), os.path.join(os.getcwd(), s)]):
        if os.path.isfile(c):
            return c
    base = os.path.basename(s)
    for root, dirs, names in os.walk(folder):
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS]
        if base in names:
            return os.path.join(root, base)
    return None


def cmd_pages(a, be):
    ws = os.path.abspath(a.ws) if a.ws else None
    folder = os.path.abspath(a.folder) if a.folder else (os.path.dirname(ws) if ws else os.getcwd())
    ws = ws or guess_ws(folder)
    p = resolve_src(a.src, folder, ws)
    if not p:
        say('错误：找不到文件：%s' % a.src)
        return 2
    outd = os.path.join(ws, '数据', '预览', '页面')
    clip = None
    if a.clip:
        clip = [float(x) for x in re.split(r'[,，]', a.clip)]
        if len(clip) != 4:
            say('错误：--clip 要写4个0~1之间的数，如 0.1,0.6,0.9,0.85')
            return 2
    ext = os.path.splitext(p)[1].lower()
    tag = re.sub(r'\W+', '', os.path.splitext(os.path.basename(p))[0])[:12] or 'file'
    outs = []
    if ext == '.pdf':
        if not be.can_pdf:
            say('错误：当前环境处理不了PDF。' + be.info())
            return 2
        for pg in parse_pages(a.pages, be.pdf_count(p)):
            data, e2 = be.encode(be.render(p, pg - 1, a.dpi, clip=clip), 85)
            name = '%s_p%03d%s.%s' % (tag, pg, '_局部' if clip else '', e2)
            write_bytes(os.path.join(outd, name), data)
            outs.append(os.path.join(outd, name))
    elif ext == '.docx':
        imgs = docx_images(p)
        for k in parse_pages(a.pages, len(imgs)):
            data, e2 = be.encode(be.load_image(docx_image_file(p, imgs[k - 1][1], ws), 1600), 85)
            name = '%s_图%02d.%s' % (tag, k, e2)
            write_bytes(os.path.join(outd, name), data)
            outs.append(os.path.join(outd, name))
    else:
        data, e2 = be.encode(be.load_image(p, 1600), 85)
        name = '%s_查看.%s' % (tag, e2)
        write_bytes(os.path.join(outd, name), data)
        outs.append(os.path.join(outd, name))
    for o in outs:
        say(o)
    return 0


# ============================================================ build
COLS = {'编号': ('编号', '材料编号'), '名称': ('材料名称', '名称', '证明材料'), '对应': ('对应要求或指标', '对应', '对应指标', '用途'),
        '来源': ('来源文件', '文件', '来源'), '页码': ('页码', '页', '图片序号'), '排版': ('排版', '版式'), '图注': ('图注', '说明'),
        '旋转': ('旋转', '方向')}
EMPTY_SRC = ('', '待补充', '无', '—', '-', '暂无', '缺')


def load_manifest(path):
    best = None
    for head, rows in read_md_tables(path):
        hmap = {}
        for key, names in COLS.items():
            for i, h in enumerate(head):
                if h.strip() in names:
                    hmap[key] = i
                    break
        if '编号' in hmap and '来源' in hmap:
            best = (hmap, rows)
            break
    if not best:
        raise ValueError('佐证清单里没找到表头含"编号"和"来源文件"的表格')
    hmap, rows = best
    items, order = {}, []
    for r in rows:
        def g(k):
            i = hmap.get(k)
            return r[i].strip() if i is not None and i < len(r) else ''
        code = g('编号')
        if not code or code.startswith('（') or code in ('—', '-'):
            continue
        if code not in items:
            items[code] = {'code': code, 'name': g('名称'), 'for': g('对应'), 'rows': []}
            order.append(code)
        it = items[code]
        it['name'] = it['name'] or g('名称')
        it['for'] = it['for'] or g('对应')
        it['rows'].append({'src': g('来源'), 'pages': g('页码'), 'layout': g('排版'), 'cap': g('图注'), 'rot': g('旋转')})
    return [items[c] for c in sorted(order, key=natkey)]


def cmd_build(a, be):
    man = os.path.abspath(a.manifest)
    if not os.path.isfile(man):
        say('错误：找不到佐证清单：%s' % man)
        return 2
    ws = os.path.abspath(a.ws) if a.ws else os.path.dirname(man)
    folder = os.path.abspath(a.folder) if a.folder else (os.path.dirname(ws) if os.path.basename(ws) == '悠米工作区' else os.getcwd())
    lib, outd, prev = os.path.join(ws, '图片库'), os.path.join(ws, '输出'), os.path.join(ws, '数据', '预览')
    for d in (lib, outd, prev):
        if not os.path.isdir(d):
            os.makedirs(d)
    try:
        items = load_manifest(man)
    except Exception as ex:
        say('错误：%s' % ex)
        return 2
    cache_p = os.path.join(lib, '.cache.json')
    try:
        cache = json.load(open(cache_p, encoding='utf-8'))
    except Exception:
        cache = {}
    only = set(x.strip().upper() for x in re.split(r'[,，、\s]+', a.only)) if a.only else None
    t0 = time.time()
    results, problems, unfinished = [], [], False
    for it in items:
        it['images'], it['status'] = [], '待补充'
        if it['rows'] and all(r['src'] == '不适用' for r in it['rows']):
            it['status'] = '不适用'
            results.append(it)
            continue
        seq = 0
        for r in [r for r in it['rows'] if r['src'] not in EMPTY_SRC and r['src'] != '不适用']:
            p = resolve_src(r['src'], folder, ws)
            if not p:
                problems.append((it['code'], '找不到文件：%s' % r['src']))
                continue
            ext = os.path.splitext(p)[1].lower()
            rot = parse_rotate(r['rot'])
            lay_req = r['layout'].strip()
            try:
                if ext == '.pdf':
                    if not be.can_pdf:
                        raise RuntimeError('当前环境处理不了PDF，请先运行 evidence.py check')
                    units = [('pdf', pg) for pg in parse_pages(r['pages'], be.pdf_count(p))]
                elif ext == '.docx':
                    imgs = docx_images(p)
                    if not imgs:
                        raise RuntimeError('这个Word里没有图片')
                    units = [('docx', k) for k in parse_pages(r['pages'], len(imgs))]
                elif ext in IMG_EXT:
                    units = [('img', 1)]
                else:
                    raise RuntimeError('不支持的文件类型%s（请转成PDF或JPG）' % ext)
            except Exception as ex:
                problems.append((it['code'], '%s：%s' % (r['src'], ex)))
                continue
            for kind, unit in units:
                seq += 1
                out_base = '%s_%02d' % (safe_name(it['code'], 12), seq)
                trim = kind == 'pdf' and lay_req not in ('原样', '不裁')
                key = '|'.join(str(x) for x in (os.path.abspath(p), os.path.getsize(p), int(os.path.getmtime(p)), kind, unit, rot,
                                                a.dpi, a.quality, a.max_px, trim, 'v21'))
                hit = cache.get(out_base) or {}
                fname = hit.get('file')
                skip = only is not None and it['code'].upper() not in only
                have = fname and os.path.isfile(os.path.join(lib, fname))
                if have and (skip or (hit.get('key') == key and not a.force)):
                    pass
                else:
                    if time.time() - t0 > a.time:
                        unfinished = True
                        break
                    try:
                        landscape = False
                        if kind == 'pdf':
                            box, colored, asp = be.analyze(p, unit - 1)
                            if asp:
                                pw, ph = (asp[1], asp[0]) if rot in (90, 270) else asp
                                landscape = pw > ph * 1.1
                            clip = trim_box(box) if trim else None
                            gray = colored < 0.0005
                            img = be.render(p, unit - 1, a.dpi, rotate=rot, clip=clip, gray=gray)
                            data, e2 = be.encode(img, a.quality, doc=True)
                        else:
                            src_img = docx_image_file(p, docx_images(p)[unit - 1][1], ws) if kind == 'docx' else p
                            img = be.load_image(src_img, a.max_px, rotate=rot)
                            data, e2 = be.encode(img, max(80, a.quality - 3))
                        w, h = be.size(img)
                    except Exception as ex:
                        problems.append((it['code'], '%s 第%s页/张 处理失败：%s' % (r['src'], unit, ex)))
                        seq -= 1
                        continue
                    fname = out_base + '.' + e2
                    write_bytes(os.path.join(lib, fname), data)
                    cache[out_base] = {'key': key, 'file': fname, 'w': w, 'h': h, 'kb': len(data) // 1024, 'land': landscape}
                c = cache[out_base]
                if lay_req in ('整页', '半页', '四宫格', '横版'):
                    layout = lay_req
                elif kind == 'pdf':
                    layout = '横版' if c.get('land') else '整页'
                else:
                    layout = '整页' if c.get('h', 1) > c.get('w', 1) * 1.2 else '半页'
                it['images'].append({'file': c['file'], 'src': os.path.relpath(p, folder).replace('\\', '/'), 'unit': unit, 'kind': kind,
                                     'layout': layout, 'cap': r['cap'], 'w': c.get('w'), 'h': c.get('h'), 'kb': c.get('kb')})
            if unfinished:
                break
        if unfinished:
            break
        has_prob = any(pc == it['code'] for pc, _ in problems)
        it['status'] = ('有问题' if has_prob else '已附') if it['images'] else ('有问题' if has_prob else '待补充')
        results.append(it)
    with open(cache_p, 'w', encoding='utf-8') as f:
        json.dump(cache, f, ensure_ascii=False)
    if unfinished:
        say('未完成：图片较多，本次先处理到这里（用时%d秒）。请再运行一次同样的命令继续，已处理的会自动跳过。' % (time.time() - t0))
        return 3
    write_evidence_md(results, outd)
    write_check(results, problems, ws, folder, be)
    sheets = write_check_sheets(results, lib, prev, be)
    with open(os.path.join(ws, '数据', '佐证结果.json'), 'w', encoding='utf-8') as f:
        json.dump([{k: v for k, v in it.items() if k != 'rows'} for it in results], f, ensure_ascii=False, indent=1)
    n_img = sum(len(it['images']) for it in results)
    total = sum(im['kb'] or 0 for it in results for im in it['images']) / 1024.0
    cnt = {}
    for it in results:
        cnt[it['status']] = cnt.get(it['status'], 0) + 1
    say('证明材料生成完成：%d份材料（已附%d、待补充%d、有问题%d、不适用%d），图片%d张，约%.1f MB，用时%d秒。' % (
        len(results), cnt.get('已附', 0), cnt.get('待补充', 0), cnt.get('有问题', 0), cnt.get('不适用', 0), n_img, total, time.time() - t0))
    say('  附件4正文：%s' % os.path.join(outd, '附件4_证明材料.md'))
    say('  核对表：%s' % os.path.join(ws, '数据', '佐证核对表.md'))
    for s in sheets:
        say('  核对图：%s' % s)
    for code, msg in problems:
        say('  ⚠ %s：%s' % (code, msg))
    many = [it for it in results if len(it['images']) > 8]
    for it in many:
        say('  提示：%s %s 放了%d页，超过8页，请按K06-4取页规则确认是否都需要。' % (it['code'], it['name'], len(it['images'])))
    if total > 40:
        say('提示：图片总量超过40MB，Word会比较大。可精简页数，或加 --dpi 170 重新生成。')
    if a.pdf:
        write_item_pdfs(results, lib, os.path.join(outd, '佐证PDF'), a.max_mb, be)
    say('下一步：逐张查看核对图，确认每张图与编号、名称一致，方向正确、清晰完整、没有露出不该露的信息。')
    return 0



def write_evidence_md(results, outd):
    L = ['<!-- 版式: 附件 -->', '### 证明材料清单', '',
         '| 编号 | 材料名称 | 对应要求或指标 | 页数 | 状态 |', '|---|---|---|---|---|']
    for it in results:
        if it['status'] == '不适用':
            continue
        st = {'已附': '已附', '待补充': '【待补充】'}.get(it['status'], '【待补充：有问题，见核对表】')
        L.append('| 附件4-%s | %s | %s | %s | %s |' % (it['code'], it['name'] or '', it['for'] or '', len(it['images']) or '—', st))
    L.append('')
    for it in results:
        if it['status'] == '不适用':
            continue
        ims = it['images']
        head = '### 附件4-%s %s' % (it['code'], it['name'] or '')
        if not ims:
            L += ['<!-- 分页 -->', head, '', '【待补充：%s（%s）】' % (it['name'] or '证明材料', it['for'] or '佐证')]
            continue
        n = len(ims)
        first = True
        half_on_page = 0
        grid_buf = []

        def flush_grid():
            for g in range(0, len(grid_buf), 2):
                if g and g % 4 == 0:
                    L.append('<!-- 分页 -->')
                L.append(' '.join('![%s](../图片库/%s)' % (x['cap'] or it['name'], x['file']) for x in grid_buf[g:g + 2]))
            del grid_buf[:]
        for i, im in enumerate(ims):
            rel = '../图片库/' + im['file']
            lay = im['layout']
            page_cap = ('（第%d页，共%d页）' % (i + 1, n)) if n > 1 else ''
            if lay == '横版':
                flush_grid()
                L.append('<!-- 横版开始 -->')
                if first:
                    L.append(head)
                L.append('![%s](%s){横版}' % (im['cap'] or page_cap, rel))
                L.append('<!-- 横版结束 -->')
                half_on_page = 0
            elif lay == '四宫格':
                if first:
                    L += ['<!-- 分页 -->', head]
                grid_buf.append(im)
            elif lay == '半页':
                flush_grid()
                if first:
                    L += ['<!-- 分页 -->', head]
                elif half_on_page % 2 == 0:
                    L.append('<!-- 分页 -->')
                L.append('![%s](%s){半页}' % (im['cap'] or ('%s（%d）' % (it['name'], i + 1) if n > 1 else it['name']), rel))
                half_on_page += 1
            else:
                flush_grid()
                L.append('<!-- 分页 -->')
                if first:
                    L.append(head)
                L.append('![%s](%s){整页}' % (im['cap'] or page_cap, rel))
                half_on_page = 0
            first = False
        flush_grid()
    write_text(os.path.join(outd, '附件4_证明材料.md'), '\n'.join(L) + '\n')


def write_check(results, problems, ws, folder, be):
    L = ['# 佐证核对表（内部使用，不提交）', '', '资料文件夹：%s ｜ 生成：%s ｜ 处理方式：%s' % (folder, time.strftime('%Y-%m-%d %H:%M'), be.name), '',
         '| 编号 | 材料名称 | 状态 | 来源文件 | 页码/序号 | 生成图片 | 版式 | 像素 | 大小KB |', '|---|---|---|---|---|---|---|---|---|']
    for it in results:
        if not it['images']:
            L.append('| %s | %s | %s | — | — | — | — | — | — |' % (it['code'], it['name'], it['status']))
        for im in it['images']:
            L.append('| %s | %s | %s | %s | %s | %s | %s | %sx%s | %s |' % (
                it['code'], it['name'], it['status'], im['src'], im['unit'], im['file'], im['layout'], im['w'], im['h'], im['kb']))
    if problems:
        L += ['', '## 需要处理的问题', ''] + ['- %s：%s' % (c, m) for c, m in problems]
    L += ['', '## 核对要点', '', '1. 每张图与编号、材料名称一致；', '2. 方向正确（不对就在佐证清单"旋转"栏填90/180/270，重新生成）；',
          '3. 清晰、完整、页序正确；关键页（封面、结论、签章、有效期）都在；', '4. 证书在有效期内、主体与营业执照一致；',
          '5. 不该露出的信息（身份证号、银行账号、未脱敏的名称等）已遮挡；', '6. 页数合适：不缺关键页，也不堆无关页（K06-4）。']
    write_text(os.path.join(ws, '数据', '佐证核对表.md'), '\n'.join(L) + '\n')


def write_check_sheets(results, lib, prev, be):
    if not be.can_sheet:
        return []
    cells = [(os.path.join(lib, im['file']), '%s-%d' % (it['code'], k)) for it in results for k, im in enumerate(it['images'], 1)]
    out = []
    for s in range(0, len(cells), 12):
        group = []
        for path, label in cells[s:s + 12]:
            try:
                group.append((be.thumb_image(path, 360, 460), label))
            except Exception:
                group.append((None, label + ' ?'))
        data, e2 = be.encode(be.sheet(group, 4, 360, 460), 72)
        name = '核对图_%02d.%s' % (s // 12 + 1, e2)
        write_bytes(os.path.join(prev, name), data)
        out.append(os.path.join(prev, name))
    return out


# ============================================================ PDF（纯标准库写，每份材料一个）
def jpeg_components(data):
    i, n = 2, len(data)
    while i + 4 <= n:
        if data[i] != 0xFF:
            i += 1
            continue
        m = data[i + 1]
        if m == 0xFF:
            i += 1
            continue
        if m in (0xD8, 0x01) or 0xD0 <= m <= 0xD7:
            i += 2
            continue
        seg = struct.unpack('>H', data[i + 2:i + 4])[0]
        if m in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
            h, w = struct.unpack('>HH', data[i + 5:i + 9])
            return w, h, data[i + 9]
        i += 2 + seg
    return 0, 0, 3


def write_pdf(pages, out_path, stamps=None):
    """pages：JPEG字节列表，每张一页（A4，横图用横版）。stamps：每页右上角小字（只支持英文数字）。"""
    objs = []

    def add(b):
        objs.append(b)
        return len(objs)
    cat, pages_id = add(None), add(None)
    font_id = add(b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>') if stamps else None
    kids = []
    for k, jpg in enumerate(pages):
        w, h, comp = jpeg_components(jpg)
        cs = {1: '/DeviceGray', 3: '/DeviceRGB', 4: '/DeviceCMYK'}.get(comp, '/DeviceRGB')
        img = add(b'<< /Type /XObject /Subtype /Image /Width %d /Height %d /ColorSpace %s /BitsPerComponent 8 /Filter /DCTDecode /Length %d >>\nstream\n'
                  % (w, h, cs.encode(), len(jpg)) + jpg + b'\nendstream')
        PW, PH = (842.0, 595.0) if w > h * 1.05 else (595.0, 842.0)
        mg = 24.0
        s = min((PW - 2 * mg) / max(w, 1), (PH - 2 * mg) / max(h, 1))
        dw, dh = w * s, h * s
        cmd = 'q %.2f 0 0 %.2f %.2f %.2f cm /Im0 Do Q' % (dw, dh, (PW - dw) / 2, (PH - dh) / 2)
        res = b'<< /XObject << /Im0 %d 0 R >>' % img
        if stamps:
            lab = re.sub(r'[^\x20-\x7E]', '', stamps[k]).replace('(', r'\(').replace(')', r'\)')
            cmd += ' BT /F1 9 Tf 0.6 0 0 rg %.2f %.2f Td (%s) Tj ET' % (PW - mg - 50, PH - mg / 2 - 4, lab)
            res += b' /Font << /F1 %d 0 R >>' % font_id
        res += b' >>'
        content = cmd.encode('latin-1')
        cid = add(b'<< /Length %d >>\nstream\n' % len(content) + content + b'\nendstream')
        kids.append(add(b'<< /Type /Page /Parent %d 0 R /MediaBox [0 0 %.2f %.2f] /Resources %s /Contents %d 0 R >>'
                        % (pages_id, PW, PH, res, cid)))
    objs[cat - 1] = b'<< /Type /Catalog /Pages %d 0 R >>' % pages_id
    objs[pages_id - 1] = b'<< /Type /Pages /Kids [%s] /Count %d >>' % (b' '.join(b'%d 0 R' % k for k in kids), len(kids))
    buf = io.BytesIO()
    buf.write(b'%PDF-1.4\n%\xe2\xe3\xcf\xd3\n')
    offs = []
    for i, o in enumerate(objs, 1):
        offs.append(buf.tell())
        buf.write(b'%d 0 obj\n' % i + o + b'\nendobj\n')
    xref = buf.tell()
    buf.write(b'xref\n0 %d\n0000000000 65535 f \n' % (len(objs) + 1))
    for o in offs:
        buf.write(b'%010d 00000 n \n' % o)
    buf.write(b'trailer\n<< /Size %d /Root %d 0 R >>\nstartxref\n%d\n%%%%EOF\n' % (len(objs) + 1, cat, xref))
    write_bytes(out_path, buf.getvalue())


def write_item_pdfs(results, lib, outd, max_mb, be):
    made, failed = [], []
    limit = max_mb * 1048576
    for it in results:
        jpgs = []
        for im in it['images']:
            p = os.path.join(lib, im['file'])
            if not os.path.isfile(p):
                continue
            data = open(p, 'rb').read()
            if data[:2] != b'\xff\xd8':
                if not be.can_resize:
                    failed.append((it['code'], '图片不是JPG，当前环境无法转换'))
                    continue
                data, _ = be.encode(be.load_image(p, 4000), 85)
            jpgs.append(data)
        if not jpgs:
            continue
        base = '%s_%s' % (safe_name(it['code'], 12), safe_name(it['name'] or '证明材料', 30))
        parts, cur, size = [], [], 0
        for d in jpgs:
            if cur and size + len(d) > limit:
                parts.append(cur)
                cur, size = [], 0
            cur.append(d)
            size += len(d)
        parts.append(cur)
        for k, part in enumerate(parts, 1):
            name = base + ('' if len(parts) == 1 else '_%d' % k) + '.pdf'
            try:
                write_pdf(part, os.path.join(outd, name))
                made.append((name, len(part), sum(len(x) for x in part) / 1048576.0))
            except Exception as ex:
                failed.append((name, str(ex)))
    say('按编号的PDF（%s）：' % outd)
    for n, pg, mb in made:
        say('  %s　%d页　%.1f MB' % (n, pg, mb))
    for n, msg in failed:
        say('  ⚠ %s：%s' % (n, msg))
    say('提醒：这是可选材料，用于平台"一个上传位一个文件"；如被WorkBuddy安全策略拦截，可在电脑终端自己运行同一命令，或在Word里把附件另存为PDF后按核对表页码拆分。')
    return made


def cmd_pdf(a, be):
    ws = os.path.abspath(a.ws)
    res_p = os.path.join(ws, '数据', '佐证结果.json')
    if not os.path.isfile(res_p):
        say('错误：还没有生成证明材料图片，请先运行 evidence.py build 佐证清单.md')
        return 2
    results = json.load(open(res_p, encoding='utf-8'))
    write_item_pdfs(results, os.path.join(ws, '图片库'), os.path.join(ws, '输出', '佐证PDF'), a.max_mb, be)
    return 0


# ============================================================ audit：查漏
KEYWORDS = {'A1': '营业执照|统一社会信用代码',
    'A2': '规模以上|规上|联网直报',
    'A3': '信用信息|信用报告|信用中国',
    'A4': '审计报告|财务报表',
    'A5': '企业简介|发展历程|主营业务',
    'B1': '成熟度|自评估|39116|c3mep',
    'B2': '(基础级|先进级|卓越级|领航级).{0,8}(名单|认定|公示|证书)',
    'B3': '数字化车间|示范工厂|5G工厂|标杆|灯塔',
    'C1': '规划|建设方案|总体架构',
    'C2': '领导小组|数字化部|信息化部|智能制造部',
    'C3': '人才|培训',
    'C4': '总投资|投资汇总|集成商',
    'D1': '系统清单|ERP|MES|WMS|PLM|SCADA',
    'D2': '设备清单|设备台账|数控|联网率',
    'D3': '网络|机房|算力|数据中心',
    'D4': '等保|等级保护|网络安全|测评',
    'F1': '基期|OEE|不良率|交付率|数控化率',
    'F2': '效益|投资回报|降本',
    'F3': '先进性|对标|领先',
    'G1': '专利|软件著作权|软著',
    'G2': '标准|团体标准|企业标准',
    'G3': '获奖|荣誉',
    'G4': '解决方案|推广|对外输出',
    'G5': '人才培养|培训体系',
    'V1': '视频|宣传片',
    'S01': '工厂数字化规划设计',
    'S02': '数字基础设施建设',
    'S03': '数字孪生',
    'S04': '产品数字化设计|PLM|CAD',
    'S05': '虚拟验证|仿真',
    'S06': '工艺数字化设计|CAPP|工艺知识库',
    'S07': '制造工程优化|虚拟调试',
    'S08': '生产计划|APS',
    'S09': '排产',
    'S10': '生产进度|看板',
    'S11': '动态调度',
    'S12': '仓储|WMS|立体库',
    'S13': '物料配送|AGV|AMR',
    'S14': '危险作业|机器人',
    'S15': '安全一体化|安全管控',
    'S16': '能源管控|能源管理|EMS',
    'S17': '碳资产|碳排放|碳足迹',
    'S18': '污染在线|在线监测',
    'S19': '网络协同|协同制造',
    'S20': '柔性产线|换产',
    'S21': '工艺动态优化|参数优化',
    'S22': '先进过程控制|APC|MPC',
    'S23': '人机协同|协作机器人',
    'S24': '在线检测|视觉检测|机器视觉',
    'S25': '质量追溯|追溯',
    'S26': '质量分析|根因',
    'S27': '设备运行监控|SCADA|设备联网',
    'S28': '故障诊断|预测性维护|故障预测',
    'S29': '设备维修|维修工单',
    'S30': '经营决策|驾驶舱|BI',
    'S31': '精益',
    'S32': '规模化定制|个性化定制',
    'S33': '精准营销|CRM',
    'S34': '远程运维',
    'S35': '增值服务',
    'S36': '客户服务|智能客服',
    'S37': '供应商|SRM',
    'S38': '采购计划',
    'S39': '供应链风险',
    'S40': '物流智能配送|TMS|运输管理'}


def cmd_audit(a, be):
    ws = os.path.abspath(a.ws)
    idx = load_index(ws)
    man = os.path.join(ws, '佐证清单.md')
    if not idx or not os.path.isfile(man):
        say('错误：请先运行 scan（生成资料清单）并建立 佐证清单.md')
        return 2
    folder = idx.get('folder') or os.path.dirname(ws)
    items = load_manifest(man)
    used = {}
    for it in items:
        for r in it['rows']:
            if r['src'] in EMPTY_SRC or r['src'] == '不适用':
                continue
            p = resolve_src(r['src'], folder, ws)
            if not p:
                continue
            rel = os.path.relpath(p, folder).replace('\\', '/')
            s = used.setdefault(rel, set())
            if rel.lower().endswith('.pdf'):
                try:
                    s.update(parse_pages(r['pages'], be.pdf_count(p)) if be.can_pdf else [])
                except Exception:
                    pass
            else:
                s.add(0)
    L = ['# 查漏报告（由 evidence.py audit 生成，%s）' % time.strftime('%Y-%m-%d %H:%M'), '',
         '用法：逐条查看，有用的登记进佐证清单（写F编号和页码）、事实写进素材库；确认没用的可忽略。', '',
         '## 一、"待补充"的证明材料可能在哪里（按文字检索）', '', '| 编号 | 材料名称 | 可能的来源（文件/页码） |', '|---|---|---|']
    texts = {}
    for f in idx.get('files', []):
        tf = f.get('textfile')
        if tf and os.path.isfile(os.path.join(ws, tf)):
            texts[f['id']] = (f['path'], open(os.path.join(ws, tf), encoding='utf-8').read())
    pending = [it for it in items if not [r for r in it['rows'] if r['src'] not in EMPTY_SRC]]
    for it in pending:
        pats = [KEYWORDS[it['code']]] if it['code'] in KEYWORDS else []
        nm = re.sub(r'[（(].*?[)）]', '', it['name'] or '')
        if len(nm) >= 4:
            pats.append(re.escape(nm[:8]))
        hits = []
        for fid, (path, txt) in texts.items():
            for pat in pats:
                if re.search(pat, txt):
                    pages = sorted(set(int(m.group(1)) for m in re.finditer(r'=== 第(\d+)页 ===\n([^=]*)', txt) if re.search(pat, m.group(2))))
                    hits.append('%s %s%s' % (fid, path, ('（第%s页）' % ','.join(map(str, pages[:8]))) if pages else ''))
                    break
        L.append('| %s | %s | %s |' % (it['code'], it['name'], '；'.join(hits[:5]) if hits else '文字稿里没找到（扫描件请看下面第二部分的缩略图）'))
    L += ['', '## 二、还没有用到的资料（文件或页）', '', '| 编号 | 文件 | 没用到的页 | 缩略图 |', '|---|---|---|---|']
    for f in idx.get('files', []):
        if f.get('type') in ('旧格式', '压缩包', '视频', '其他', ''):
            continue
        u = used.get(f['path'])
        if f.get('type') == 'PDF' and isinstance(f.get('pages'), int):
            rest = [i for i in range(1, f['pages'] + 1) if not u or i not in u]
            if rest:
                L.append('| %s | %s | %s | %s |' % (f['id'], f['path'], compress_ranges(rest), '；'.join(f.get('previews', []))))
        elif not u:
            L.append('| %s | %s | 整个文件 | %s |' % (f['id'], f['path'], '；'.join(f.get('previews', [])) or (f.get('textfile') or '')))
    lp = os.path.join(ws, '场景台账.md')
    if os.path.isfile(lp):
        L += ['', '## 三、已建场景的证据（对照场景台账）', '']
        built = []
        for head, rows in read_md_tables(lp):
            hc = [re.sub(r'[（(].*?[)）]', '', h).strip() for h in head]
            if '编号' in hc and '状态' in hc:
                ino, ist = hc.index('编号'), hc.index('状态')
                inm = hc.index('场景名称') if '场景名称' in hc else None
                for r in rows:
                    mm = re.match(r'^[Ss]?0*(\d{1,2})$', r[ino].strip()) if ino < len(r) else None
                    if mm and ist < len(r) and any(x in r[ist] for x in ('已建', '已上线', '在用', '运行')):
                        built.append((int(mm.group(1)), r[inm].strip() if inm is not None and inm < len(r) else ''))
                break
        have = set(it['code'].upper() for it in items if [r for r in it['rows'] if r['src'] not in EMPTY_SRC and r['src'] != '不适用'])
        miss = [(n, nm) for n, nm in built if ('S%02d' % n) not in have]
        if miss:
            L += ['| 场景 | 名称 | 问题 |', '|---|---|---|'] + ['| S%02d | %s | 已建但佐证清单里没有登记截图或照片 |' % (n, nm) for n, nm in miss]
        else:
            L.append('已建场景%d个，都已登记证据。' % len(built))
    L += ['', '## 四、请逐项确认', '', '1. 第一部分的候选来源：打开对应页确认是不是这份材料，是就登记；',
          '2. 第二部分没用到的页：看缩略图，凡是证书、批复、报告关键页、制度、照片、台账等能证明某项要求或指标的，都要登记；',
          '3. 还要回头看：素材库里每条"✅有证明"的事实，佐证清单里是否都有对应编号；', '4. 处理完重新运行 build，再生成Word。']
    write_text(os.path.join(ws, '数据', '查漏报告.md'), '\n'.join(L) + '\n')
    say('查漏报告：%s（待补充%d项；有未用到资料的文件%d个）' % (os.path.join(ws, '数据', '查漏报告.md'), len(pending),
                                                 sum(1 for l in L if l.startswith('| F'))))
    return 0


def compress_ranges(nums):
    out, s = [], None
    for i, n in enumerate(nums):
        if s is None:
            s = p = n
        elif n == p + 1:
            p = n
        else:
            out.append(str(s) if s == p else '%d-%d' % (s, p))
            s = p = n
    if s is not None:
        out.append(str(s) if s == p else '%d-%d' % (s, p))
    return ','.join(out)


# ============================================================ video：申报视频规格检查（只读文件头，不改视频）
def _atoms(f, start, end):
    pos = start
    while pos + 8 <= end:
        f.seek(pos)
        hdr = f.read(8)
        if len(hdr) < 8:
            return
        size, typ = struct.unpack('>I4s', hdr)
        hlen = 8
        if size == 1:
            size = struct.unpack('>Q', f.read(8))[0]
            hlen = 16
        elif size == 0:
            size = end - pos
        if size < hlen:
            return
        yield typ, pos + hlen, pos + size
        pos += size


def video_info(path):
    """返回 {'mb','fmt','dur','dur_txt','w','h'}；时长和分辨率只解析 MP4/MOV。"""
    info = {'mb': os.path.getsize(path) / 1048576.0, 'fmt': os.path.splitext(path)[1].lower().lstrip('.'), 'dur': None, 'w': None, 'h': None}
    if info['fmt'] in ('mp4', 'mov', 'm4v'):
        try:
            end = os.path.getsize(path)
            with open(path, 'rb') as f:
                for typ, a, b in _atoms(f, 0, end):
                    if typ != b'moov':
                        continue
                    for t2, a2, b2 in _atoms(f, a, b):
                        if t2 == b'mvhd':
                            f.seek(a2)
                            ver = f.read(1)[0]
                            f.read(3)
                            if ver == 1:
                                f.read(16)
                                ts, du = struct.unpack('>IQ', f.read(12))
                            else:
                                f.read(8)
                                ts, du = struct.unpack('>II', f.read(8))
                            if ts:
                                info['dur'] = du / float(ts)
                        elif t2 == b'trak' and not info['w']:
                            for t3, a3, b3 in _atoms(f, a2, b2):
                                if t3 == b'tkhd':
                                    f.seek(a3)
                                    ver = f.read(1)[0]
                                    f.read(3)
                                    f.read(32 if ver == 1 else 20)
                                    f.read(8 + 8 + 36)
                                    w, h = struct.unpack('>II', f.read(8))
                                    if w and h:
                                        info['w'], info['h'] = w >> 16, h >> 16
        except Exception:
            pass
    if info['dur']:
        m, sec = divmod(int(round(info['dur'])), 60)
        info['dur_txt'] = '%d分%02d秒' % (m, sec)
    return info


def cmd_video(a, be):
    target = os.path.abspath(a.path)
    files = []
    if os.path.isdir(target):
        for root, dirs, names in os.walk(target):
            dirs[:] = [d for d in dirs if d not in SKIP_DIRS]
            files += [os.path.join(root, n) for n in sorted(names) if os.path.splitext(n)[1].lower() in ('.mp4', '.mov', '.avi', '.wmv', '.mkv', '.rmvb', '.flv', '.m4v')]
    elif os.path.isfile(target):
        files = [target]
    if not files:
        say('没有找到视频文件：%s' % target)
        return 2
    fmts = [x.strip().lower().lstrip('.') for x in re.split(r'[,，、\s]+', a.formats) if x.strip()]
    L = ['# 申报视频规格检查（%s）' % time.strftime('%Y-%m-%d %H:%M'), '',
         '要求（以当年当地通知为准）：时长≤%g分钟｜大小≤%gMB｜格式：%s%s' % (a.max_min, a.max_mb, '、'.join(fmts), ('｜命名：%s' % a.name) if a.name else ''), '',
         '| 文件 | 格式 | 大小 | 时长 | 分辨率 | 结论 |', '|---|---|---|---|---|---|']
    bad = 0
    for p in files:
        vi = video_info(p)
        probs = []
        if vi['fmt'] not in fmts:
            probs.append('格式不在允许范围')
        if vi['mb'] > a.max_mb:
            probs.append('超过大小上限')
        if vi['dur'] is None:
            probs.append('时长读不出（非MP4/MOV），请用播放器确认')
        elif vi['dur'] > a.max_min * 60:
            probs.append('超过时长上限')
        if vi['w'] and vi['w'] < 1280:
            probs.append('分辨率偏低（建议1920×1080）')
        if a.name and os.path.splitext(os.path.basename(p))[0] != a.name:
            probs.append('文件名应为"%s"' % a.name)
        bad += 1 if probs else 0
        L.append('| %s | %s | %.1f MB | %s | %s | %s |' % (os.path.basename(p), vi['fmt'], vi['mb'], vi.get('dur_txt') or '—',
                                                         ('%dx%d' % (vi['w'], vi['h'])) if vi['w'] else '—', ('❌ ' + '；'.join(probs)) if probs else '✅ 符合'))
        if vi['dur'] and vi['mb'] > a.max_mb:
            L.append('|  |  |  |  |  | 压缩建议：总码率不超过约 %.1f Mbps（%g MB×8÷%d秒），留一成余量 |' % (a.max_mb * 8 / vi['dur'], a.max_mb, vi['dur']))
    L += ['', '说明：只检查规格，不检查内容。内容要求见K20：只拍本厂真实场景，画面已清理工艺参数、客户订单、人脸工牌等。']
    ws = os.path.abspath(a.ws) if a.ws else None
    if ws:
        write_text(os.path.join(ws, '数据', '视频检查.md'), '\n'.join(L) + '\n')
    for l in L[4:]:
        say(l)
    say('视频检查：%d个文件，%d个需要处理%s' % (len(files), bad, ('；结果已写入 %s' % os.path.join(ws, '数据', '视频检查.md')) if ws else ''))
    return 0


# ============================================================ 入口
def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='悠米一下·证明材料处理（图片附件）')
    sub = ap.add_subparsers(dest='cmd')
    sub.add_parser('check')
    s1 = sub.add_parser('scan')
    s1.add_argument('folder')
    s1.add_argument('--ws')
    s1.add_argument('--per', type=int, default=20)
    s1.add_argument('--time', type=int, default=170)
    s2 = sub.add_parser('pages')
    s2.add_argument('src')
    s2.add_argument('pages', nargs='?', default='1')
    s2.add_argument('--ws')
    s2.add_argument('--folder')
    s2.add_argument('--dpi', type=int, default=110)
    s2.add_argument('--clip')
    s3 = sub.add_parser('build')
    s3.add_argument('manifest')
    s3.add_argument('--folder')
    s3.add_argument('--ws')
    s3.add_argument('--dpi', type=int, default=200)
    s3.add_argument('--quality', type=int, default=88)
    s3.add_argument('--max-px', dest='max_px', type=int, default=2400)
    s3.add_argument('--only')
    s3.add_argument('--force', action='store_true')
    s3.add_argument('--time', type=int, default=170)
    s3.add_argument('--pdf', action='store_true')
    s3.add_argument('--max-mb', dest='max_mb', type=float, default=10)
    s4 = sub.add_parser('pdf')
    s4.add_argument('ws')
    s4.add_argument('--max-mb', dest='max_mb', type=float, default=10)
    s5 = sub.add_parser('audit')
    s5.add_argument('ws')
    s6 = sub.add_parser('video')
    s6.add_argument('path')
    s6.add_argument('--max-min', dest='max_min', type=float, default=8)
    s6.add_argument('--max-mb', dest='max_mb', type=float, default=200)
    s6.add_argument('--formats', default='mp4,avi,mov,mkv,rmvb')
    s6.add_argument('--name', default='')
    s6.add_argument('--ws')
    a = ap.parse_args(argv)
    if not a.cmd:
        ap.print_help()
        return 1
    be = get_backend()
    if a.cmd == 'check':
        say('图片处理方式：' + be.info())
        if isinstance(be, MuBackend):
            say('  旋转方向校准：%s；照片方向信息：%s' % ('正常' if be.cw_sign == 1 else '已自动修正', '自动转正' if be.exif_auto else '由脚本转正'))
        if not be.can_pdf:
            say('提示：处理PDF需要 PyMuPDF（WorkBuddy自带的Python一般已有）。')
        return 0
    try:
        return {'scan': cmd_scan, 'pages': cmd_pages, 'build': cmd_build, 'pdf': cmd_pdf, 'audit': cmd_audit, 'video': cmd_video}[a.cmd](a, be)
    except ValueError as ex:
        say('错误：%s' % ex)
        return 2


if __name__ == '__main__':
    sys.exit(main() or 0)
