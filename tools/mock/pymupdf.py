# 测试用的 PyMuPDF 替身（用 pypdfium2 + Pillow 模拟本技能用到的接口和语义），只用于在没有 PyMuPDF 的环境里走通代码路径
import io, os, math
import pypdfium2 as pdfium
from PIL import Image, ImageOps, ImageDraw
VersionBind = 'mock-1.26'
csRGB = 'RGB'
csGRAY = 'L'
EXIF_AUTO = os.environ.get('MOCK_EXIF_AUTO', '1') == '1'
class Rect:
    def __init__(self, x0, y0, x1, y1): self.x0, self.y0, self.x1, self.y1 = float(x0), float(y0), float(x1), float(y1)
    width = property(lambda s: s.x1 - s.x0); height = property(lambda s: s.y1 - s.y0)
class IRect(Rect): pass
class Matrix:
    def __init__(self, a=1, b=None, *rest):
        self.sx = float(a); self.sy = float(a if b is None else b); self.rot = 0
    def prerotate(self, deg): self.rot = (self.rot + deg) % 360; return self
class Pixmap:
    def __init__(self, *args):
        if len(args) >= 2 and isinstance(args[1], Rect):
            r = args[1]; self.img = Image.new('RGB', (int(r.width), int(r.height)), (0, 0, 0))
        elif len(args) == 1 and isinstance(args[0], Image.Image):
            self.img = args[0] if args[0].mode in ('RGB', 'L') else args[0].convert('RGB')
        else:
            raise TypeError('unsupported Pixmap args')
    width = property(lambda s: s.img.size[0]); height = property(lambda s: s.img.size[1])
    alpha = 0
    n = property(lambda s: 1 if s.img.mode == 'L' else 3)
    stride = property(lambda s: s.img.size[0] * (1 if s.img.mode == 'L' else 3))
    samples = property(lambda s: s.img.tobytes())
    def clear_with(self, v): self.img = Image.new('RGB', self.img.size, (v, v, v))
    def pixel(self, x, y): return self.img.getpixel((x, y))
    def tobytes(self, output='png', jpg_quality=95):
        b = io.BytesIO()
        if output in ('jpg', 'jpeg'): self.img.save(b, 'JPEG', quality=jpg_quality)
        else: self.img.save(b, 'PNG')
        return b.getvalue()
def _apply(img, matrix, clip_px=None):
    if clip_px: img = img.crop(clip_px)
    w, h = img.size
    img = img.resize((max(1, int(round(w * matrix.sx))), max(1, int(round(h * matrix.sy)))))
    if matrix.rot: img = img.rotate(-matrix.rot, expand=True)   # MuPDF: 正角度＝视觉顺时针
    return img
class _Canvas:
    def __init__(self, w, h): self.img = Image.new('RGB', (int(w), int(h)), (255, 255, 255)); self.draw = ImageDraw.Draw(self.img)
class Page:
    def __init__(self, kind, src=None, idx=0, w=0, h=0):
        self.kind, self.src, self.idx = kind, src, idx
        if kind == 'pdf':
            pw, ph = src[idx].get_size(); self.rect = Rect(0, 0, pw, ph)
        elif kind == 'img':
            self.rect = Rect(0, 0, src.size[0], src.size[1])
        else:
            self.canvas = _Canvas(w, h); self.rect = Rect(0, 0, w, h)
    def _base(self, scale=1.0):
        if self.kind == 'pdf': return self.src[self.idx].render(scale=scale).to_pil().convert('RGB'), scale
        if self.kind == 'img': return self.src, 1.0
        return self.canvas.img, 1.0
    def get_pixmap(self, matrix=None, alpha=False, clip=None, dpi=None, colorspace=None):
        matrix = matrix or Matrix(1, 1)
        if self.kind == 'pdf':
            img, sc = self._base(matrix.sx); m2 = Matrix(1, 1); m2.rot = matrix.rot
            cp = (int(clip.x0 * sc), int(clip.y0 * sc), int(clip.x1 * sc), int(clip.y1 * sc)) if clip else None
            out = _apply(img, m2, cp)
        else:
            img, sc = self._base()
            cp = (int(clip.x0), int(clip.y0), int(clip.x1), int(clip.y1)) if clip else None
            out = _apply(img, matrix, cp)
        return Pixmap(out.convert('L') if colorspace == 'L' else out)
    def get_text(self):
        if self.kind == 'pdf': return self.src[self.idx].get_textpage().get_text_range()
        return ''
    def draw_rect(self, rect, color=None, fill=None, width=1):
        c = lambda t: tuple(int(v * 255) for v in t) if t else None
        self.canvas.draw.rectangle([rect.x0, rect.y0, rect.x1 - 1, rect.y1 - 1], fill=c(fill), outline=c(color))
    def insert_image(self, rect, pixmap=None, keep_proportion=True, **kw):
        im = pixmap.img.copy(); im.thumbnail((int(rect.width), int(rect.height)))
        x = int(rect.x0 + (rect.width - im.size[0]) / 2); y = int(rect.y0 + (rect.height - im.size[1]) / 2)
        self.canvas.img.paste(im, (x, y))
    def insert_text(self, point, text, fontsize=11, color=None, **kw):
        self.canvas.draw.text((point[0], point[1] - fontsize), text, fill=tuple(int(v * 255) for v in (color or (0, 0, 0))))
class Document:
    def __init__(self, path=None):
        self.pages, self.needs_pass = [], False
        if path is None: self.kind = 'new'; return
        if path.lower().endswith('.pdf'):
            self.kind = 'pdf'; self.pdf = pdfium.PdfDocument(path)
            self.pages = [Page('pdf', self.pdf, i) for i in range(len(self.pdf))]
        else:
            self.kind = 'img'; im = Image.open(path)
            if EXIF_AUTO: im = ImageOps.exif_transpose(im)
            self.pages = [Page('img', im.convert('RGB'))]
    page_count = property(lambda s: len(s.pages))
    def __getitem__(self, i): return self.pages[i]
    def new_page(self, width=595, height=842): p = Page('new', w=width, h=height); self.pages.append(p); return p
    def close(self): pass
def open(path=None, *a, **k): return Document(path)
