#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
悠米一下·排版脚本：Markdown → Word（.docx）。只用 Python 标准库，可离线运行。  v2.0
用法：
  python md2docx.py 输入.md 输出.docx [--cover] [--replace 替换表.json] [--font 宋体|仿宋] [--keep-chat] [--title 标题]
  --cover     第一个一级标题及其后紧跟的几行做成封面（单独一页，不编页码）
  --replace   保密模式：用 JSON 中的真实信息替换文中的【代号】，在本机完成，例如 {"【企业全称】": "某某公司"}
  --font      正文字体，默认宋体
  --keep-chat 保留"📄第X段""回复继续"等对话提示语（默认自动去掉）

支持的写法（除常规的 # 标题、段落、| 表格 |、- 列表、> 引用 外）：
  ![图注](图片路径)               单独一行：插入一张图，图注写在图下方（路径相对本 .md 文件）
  ![图注](路径){整页}             证书、文件扫描件：一页放一张，尽量放大
  ![图注](路径){半页}             照片：一页可放两张
  ![图注](路径){宽=8cm}           指定宽度
  ![图注1](a.jpg) ![图注2](b.jpg)  同一行写多张：并排放（默认每行2张；任一张加 {三列} 则每行3张）
  <!-- 分页 -->                    强制换页
  [目录]                           插入目录（Word 打开时会提示更新域，点"是"；WPS：引用→更新目录）
  <!-- 插入: 附件4_证明材料.md -->  把另一个 .md 文件的内容原样插到这里（相对本文件）
  ```流程                          画工艺流程图（方框+箭头，可在Word里直接改字）：
  下料 → 折弯 → 焊接 → 喷塑 → 装配 → 检验
  图注：图2 主要生产工艺流程
  ```
  表头写"回答"或"填写"的列         做成宽栏、加高行（访谈提纲、填空表用）
  以"表1 ""图2 "开头的短行         自动居中加粗，当表题、图题
  <!-- 版式: 附件 -->               附件版式：页边距更大方、标题黑体、图片按版心放大（也可用 --layout 附件）
  <!-- 横版开始 --> … <!-- 横版结束 -->  中间的内容放在横向页面上（横向的图纸、表格）
排版：A4；正文小四、1.5倍行距、首行缩进2字；标题黑体；表格加边框、表头浅绿底；页脚居中页码；
     【待补充】【估算】和未替换的【代号】用黄色高亮。也能识别从聊天窗口复制来的纯文字（制表符表格、"一、""（一）"标题）。
"""
import argparse
import datetime
import json
import os
import re
import struct
import sys
import zipfile
from xml.sax.saxutils import escape as _esc

W = 9026                      # 正文宽度（twip），A4 左右边距各 2.54cm
PAGE_W, PAGE_H = 11906, 16838
# 版式：上、下、左、右页边距（twip）。附件＝上3.0cm、下2.8cm、左右2.8cm（更大方），图片按版心自动放大
LAYOUTS = {'标准': (1440, 1440, 1440, 1440), '附件': (1701, 1588, 1588, 1588)}
EMU_PER_TWIP = 635
EMU_PER_CM = 360000
CJK = re.compile(r'[\u2E80-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF\u3000-\u303F]')
PH = re.compile(r'【[^【】\n]{1,80}】')
BAD = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')
NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"')
BODY, HEAD, KAI = '宋体', '黑体', '楷体'

IMG_TOKEN = re.compile(r'!\[([^\]\n]*)\]\((?:<([^>\n]+)>|([^)\n]+))\)(\{[^}\n]*\})?')
PB_LINE = re.compile(r'^\s*(<!--\s*(分页|换页|pagebreak|page-break)\s*-->|\\newpage|\\pagebreak)\s*$', re.I)
TOC_LINE = re.compile(r'^\s*(\[目录\]|\[TOC\]|\[toc\])\s*$')
INCLUDE_LINE = re.compile(r'^\s*<!--\s*(插入|include)\s*[:：]\s*(.+?)\s*-->\s*$', re.I)
CAPTION_LINE = re.compile(r'^(表|图)\s*[0-9一二三四五六七八九十]+([-—－.．][0-9]+)*[\s　]+\S')
LAYOUT_LINE = re.compile(r'^\s*<!--\s*版式\s*[:：]\s*(\S+?)\s*-->\s*$')
LAND_START = re.compile(r'^\s*<!--\s*横版开始\s*-->\s*$')
LAND_END = re.compile(r'^\s*<!--\s*横版结束\s*-->\s*$')
FILL_HEAD = re.compile(r'^(回答|答复|填写|填写内容|填写栏|回答（请填写）|请填写)$|（请填写）|（填写）')


class Ctx:
    """一次转换的上下文：收集图片、编号、提醒。"""

    def __init__(self, base_dir=None, text_width=W, rid_start=100, docpr_start=1000, media_prefix='image'):
        self.base_dir = base_dir or os.getcwd()
        self.text_width = text_width
        self.media = []            # (zip内相对word/的路径, 绝对路径, 扩展名, rId)
        self._by_path = {}
        self.rid_next = rid_start
        self.docpr_next = docpr_start
        self.media_prefix = media_prefix
        self.media_start = 1
        self.warnings = []
        self.images = 0
        self.missing = 0
        self.has_toc = False
        self.layout = '标准'
        self.margins = LAYOUTS['标准']
        self.text_height = PAGE_H - 2880
        self.landscape = False

    def set_layout(self, name):
        if name in LAYOUTS:
            self.layout, self.margins = name, LAYOUTS[name]
            t, b, l, r = self.margins
            self.text_width, self.text_height = PAGE_W - l - r, PAGE_H - t - b

    def cur_w(self):
        return (PAGE_H - self.margins[2] - self.margins[3]) if self.landscape else self.text_width

    def cur_h(self):
        return (PAGE_W - self.margins[0] - self.margins[1]) if self.landscape else self.text_height

    def warn(self, msg):
        if msg not in self.warnings:
            self.warnings.append(msg)

    def resolve(self, path):
        p = path.strip().replace('\\', os.sep).replace('/', os.sep)
        cands = [p] if os.path.isabs(p) else [os.path.join(self.base_dir, p), os.path.join(os.getcwd(), p)]
        for c in cands:
            if os.path.isfile(c):
                return os.path.abspath(c)
        return None

    def add_media(self, abspath, ext):
        if abspath in self._by_path:
            return self._by_path[abspath]
        n = len(self.media) + self.media_start
        rid = 'rId%d' % self.rid_next
        self.rid_next += 1
        target = 'media/%s%d.%s' % (self.media_prefix, n, ext)
        self.media.append((target, abspath, ext, rid))
        self._by_path[abspath] = (rid, target)
        return rid, target

    def new_docpr(self):
        self.docpr_next += 1
        return self.docpr_next


def esc(s):
    return _esc(BAD.sub('', str(s)))


def vis_len(s):
    return sum(2 if CJK.match(c) else 1 for c in str(s))


# ---------------------------------------------------------------- 图片信息（标准库读取尺寸和方向）
def image_info(path):
    """返回 (格式 'png'/'jpeg'/None, 宽, 高, EXIF方向)。读不了返回 (None,0,0,1)。"""
    try:
        with open(path, 'rb') as f:
            head = f.read(32)
            if head[:8] == b'\x89PNG\r\n\x1a\n' and head[12:16] == b'IHDR':
                w, h = struct.unpack('>II', head[16:24])
                return 'png', w, h, 1
            if head[:2] == b'\xff\xd8':
                f.seek(0)
                data = f.read()
                w, h, o = jpeg_size(data)
                if w and h:
                    return 'jpeg', w, h, o
    except OSError:
        pass
    return None, 0, 0, 1


def jpeg_size(data):
    i, n, orient, w, h = 2, len(data), 1, 0, 0
    while i + 4 <= n:
        if data[i] != 0xFF:
            i += 1
            continue
        m = data[i + 1]
        if m in (0xD8, 0x01) or 0xD0 <= m <= 0xD7:
            i += 2
            continue
        if m == 0xFF:
            i += 1
            continue
        seg = struct.unpack('>H', data[i + 2:i + 4])[0]
        if m == 0xE1 and data[i + 4:i + 10] == b'Exif\x00\x00':
            orient = exif_orientation(data[i + 10:i + 2 + seg]) or orient
        if m in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
            h, w = struct.unpack('>HH', data[i + 5:i + 9])
            break
        i += 2 + seg
    return w, h, orient


def exif_orientation(t):
    try:
        bo = '<' if t[:2] == b'II' else '>'
        off = struct.unpack(bo + 'I', t[4:8])[0]
        cnt = struct.unpack(bo + 'H', t[off:off + 2])[0]
        for k in range(cnt):
            e = off + 2 + k * 12
            tag = struct.unpack(bo + 'H', t[e:e + 2])[0]
            if tag == 0x0112:
                return struct.unpack(bo + 'H', t[e + 8:e + 10])[0]
    except Exception:
        return None
    return None


def parse_attrs(s):
    out = {}
    if not s:
        return out
    for part in re.split(r'[\s,，;；]+', s.strip('{} ')):
        if not part:
            continue
        if '=' in part:
            k, v = part.split('=', 1)
            out[k.strip()] = v.strip()
        else:
            out[part.strip()] = True
    return out


def size_emu(w, h, max_w, max_h):
    if w <= 0 or h <= 0:
        return max_w, int(max_w * 0.75)
    r = h / float(w)
    cx = max_w
    cy = cx * r
    if cy > max_h:
        cy = max_h
        cx = cy / r
    nat = 914400.0 / 130                        # 不把低分辨率图片硬放大：显示尺寸最多按130dpi算，保证清晰
    if cx > w * nat:
        cx, cy = w * nat, h * nat
    return int(cx), int(cy)


def drawing_xml(rid, cx, cy, pid, name, descr):
    return ('<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="%d" cy="%d"/>'
            '<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="%d" name="%s" descr="%s"/>'
            '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            '<pic:pic><pic:nvPicPr><pic:cNvPr id="%d" name="%s"/><pic:cNvPicPr/></pic:nvPicPr>'
            '<pic:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
            '</wp:inline></w:drawing>') % (cx, cy, pid, esc(name), esc(descr), pid, esc(name), rid, cx, cy)


def image_run(ctx, path, max_w, max_h, alt=''):
    """返回 (run_xml 或 None, 提示文字)。"""
    ap = ctx.resolve(path)
    if not ap:
        ctx.missing += 1
        ctx.warn('找不到图片：%s' % path)
        return None, '【待补充：图片缺失 %s】' % os.path.basename(path)
    fmt, w, h, orient = image_info(ap)
    if fmt is None:
        ctx.missing += 1
        ctx.warn('图片格式不支持（只支持JPG/PNG，请先用 evidence.py 转换）：%s' % path)
        return None, '【待补充：图片格式不支持 %s】' % os.path.basename(path)
    if orient not in (1, 0, None):
        ctx.warn('图片带有旋转信息，Word里方向可能不对，建议先用 evidence.py 处理：%s' % os.path.basename(ap))
    if os.path.getsize(ap) > 3 * 1024 * 1024:
        ctx.warn('图片较大（%.1f MB），建议先用 evidence.py 压缩：%s' % (os.path.getsize(ap) / 1048576.0, os.path.basename(ap)))
    ext = 'png' if fmt == 'png' else 'jpeg'
    rid, target = ctx.add_media(ap, ext)
    cx, cy = size_emu(w, h, max_w, max_h)
    pid = ctx.new_docpr()
    ctx.images += 1
    return '<w:r>' + drawing_xml(rid, cx, cy, pid, os.path.basename(target), alt or os.path.basename(ap)) + '</w:r>', ''


# ---------------------------------------------------------------- 预处理：去对话痕迹、插入子文件
def clean_chat(md):
    out = []
    for line in md.replace('\r\n', '\n').replace('\r', '\n').split('\n'):
        t = line.strip()
        if t.startswith(('📄', '📍', '👉')) or re.match(r'^回复\s*[“"「]?继续', t):
            continue
        out.append(line)
    return '\n'.join(out)


def expand_includes(md, base_dir, ctx, depth=0):
    out = []
    for line in md.replace('\r\n', '\n').replace('\r', '\n').split('\n'):
        m = INCLUDE_LINE.match(line)
        if not m:
            out.append(line)
            continue
        rel = m.group(2).strip().strip('"“”')
        p = rel if os.path.isabs(rel) else os.path.join(base_dir, rel.replace('\\', os.sep).replace('/', os.sep))
        if depth >= 5 or not os.path.isfile(p):
            ctx.warn('找不到要插入的文件：%s' % rel)
            out.append('【待补充：未找到要插入的文件 %s】' % rel)
            continue
        with open(p, encoding='utf-8-sig') as f:
            sub = f.read()
        sub_dir = os.path.dirname(os.path.abspath(p))

        def fix(mm):
            path = (mm.group(2) or mm.group(3) or '').strip()
            if path and not os.path.isabs(path):
                path = os.path.normpath(os.path.join(sub_dir, path.replace('\\', os.sep).replace('/', os.sep)))
            return '![%s](<%s>)%s' % (mm.group(1), path, mm.group(4) or '')
        sub = IMG_TOKEN.sub(fix, sub)
        out.append(expand_includes(sub, sub_dir, ctx, depth + 1))
    return '\n'.join(out)


def find_placeholders(md):
    seen, out = set(), []
    for m in PH.finditer(md):
        p = m.group(0)
        if re.match(r'^【\s*(待补充|估算|待核实)', p) or p in seen:
            continue
        seen.add(p)
        out.append(p)
    return out


def count_marks(md):
    return len(re.findall(r'【\s*待补充', md)), len(re.findall(r'【\s*估算', md)), len(re.findall(r'【\s*待核实', md))


def apply_replacements(md, mapping):
    for k, v in (mapping or {}).items():
        v = str(v if v is not None else '').strip()
        if v:
            md = md.replace(k, v)
    return md


SEP = re.compile(r'^\s*\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?\s*$')


def is_sep(line):
    return bool(line) and '-' in line and bool(SEP.match(line))


def split_row(line):
    s = line.strip()
    if s.startswith('|'):
        s = s[1:]
    if s.endswith('|'):
        s = s[:-1]
    return [c.strip() for c in s.split('|')]


def guess_heading(t, first):
    if len(t) > 40 or re.search(r'[。；，：:;,]$', t):
        return 0
    if re.match(r'^[一二三四五六七八九十]+、', t):
        return 1
    if re.match(r'^附件\s*\d+', t) and len(t) <= 30:
        return 1
    if re.match(r'^[（(][一二三四五六七八九十]+[)）]', t):
        return 2
    if first and len(t) <= 30 and re.search(r'(报告|申报书|承诺书|清单|评审|建议|自评价表|说明)$', t):
        return 1
    return 0


def image_line(t):
    """整行都是图片标记时返回 [(图注, 路径, 属性dict)]，否则 None。"""
    if '![' not in t:
        return None
    rest = IMG_TOKEN.sub('', t).strip()
    if rest:
        return None
    items = []
    for m in IMG_TOKEN.finditer(t):
        items.append((m.group(1).strip(), (m.group(2) or m.group(3) or '').strip(), parse_attrs(m.group(4))))
    return items or None


def parse(md):
    L = md.replace('\r\n', '\n').replace('\r', '\n').split('\n')
    B, i = [], 0
    while i < len(L):
        t = L[i].strip()
        if not t:
            i += 1
            continue
        if PB_LINE.match(t):
            B.append(('pb',))
            i += 1
            continue
        if LAYOUT_LINE.match(t):
            B.append(('layout', LAYOUT_LINE.match(t).group(1)))
            i += 1
            continue
        if LAND_START.match(t) or LAND_END.match(t):
            B.append(('land', bool(LAND_START.match(t))))
            i += 1
            continue
        if TOC_LINE.match(t):
            B.append(('toc',))
            i += 1
            continue
        if t.startswith('<!--'):                       # 普通注释：整段跳过
            while i < len(L) and '-->' not in L[i]:
                i += 1
            i += 1
            continue
        imgs = image_line(t)
        if imgs:
            B.append(('img', imgs))
            i += 1
            continue
        if re.match(r'^#{1,6}\s', t):
            m = re.match(r'^(#{1,6})\s+(.+?)\s*#*$', t)
            B.append(('h', len(m.group(1)), m.group(2)))
            i += 1
            continue
        if re.match(r'^(```|~~~)', t):
            info = re.sub(r'^(```|~~~)', '', t).strip()
            code = []
            i += 1
            while i < len(L) and not re.match(r'^(```|~~~)', L[i].strip()):
                code.append(L[i])
                i += 1
            i += 1
            if info in ('流程', '流程图', 'flow', 'process'):
                B.append(('flow', code))
            else:
                B.append(('code', code))
            continue
        if re.match(r'^(-\s*){3,}$|^(\*\s*){3,}$|^(_\s*){3,}$', t):
            B.append(('hr',))
            i += 1
            continue
        if '|' in t and i + 1 < len(L) and is_sep(L[i + 1]):
            rows = [split_row(t)]
            i += 2
            while i < len(L) and L[i].strip() and '|' in L[i]:
                rows.append(split_row(L[i]))
                i += 1
            B.append(('table', rows))
            continue
        if t.startswith('>'):
            q = []
            while i < len(L) and L[i].strip().startswith('>'):
                q.append(re.sub(r'^>\s?', '', L[i].strip()))
                i += 1
            B.append(('quote', q))
            continue
        if re.match(r'^[-*+]\s+', t):
            items = []
            while i < len(L) and re.match(r'^[-*+]\s+', L[i].strip()):
                items.append(re.sub(r'^[-*+]\s+', '', L[i].strip()))
                i += 1
            B.append(('ul', items))
            continue
        if '\t' in t and i + 1 < len(L) and '\t' in L[i + 1]:
            rows = []
            while i < len(L) and L[i].strip() and '\t' in L[i]:
                rows.append([c.strip() for c in L[i].split('\t')])
                i += 1
            B.append(('table', rows))
            continue
        if CAPTION_LINE.match(t) and len(t) <= 40 and not re.search(r'[。；，：:;,]$', t):
            B.append(('cap', t))
            i += 1
            continue
        gl = guess_heading(t, len(B) == 0)
        if (not gl and len(t) <= 30 and not re.search(r'[。；，：:;,]$', t)
                and i + 2 < len(L) and '\t' in L[i + 1] and '\t' in L[i + 2]):
            gl = 2
        if gl:
            B.append(('h', gl, t))
            i += 1
            continue
        B.append(('p', t))
        i += 1
    return B


def inline(text):
    s = re.sub(r'\[([^\]]+)\]\([^)]*\)', r'\1', str(text))
    s = re.sub(r'`([^`]+)`', r'\1', s)
    s = re.sub(r'<br\s*/?>', '\n', s, flags=re.I)
    out, last = [], 0

    def plain(seg):
        seg = re.sub(r'(^|[^*])\*([^*\n]+)\*', r'\1\2', seg)
        if seg:
            out.append((seg, False, False))
    for m in re.finditer(r'\*\*([^*]+)\*\*|(【[^【】\n]{1,80}】)', s):
        if m.start() > last:
            plain(s[last:m.start()])
        if m.group(1) is not None:
            for p in re.split(r'(【[^【】\n]{1,80}】)', m.group(1)):
                if p:
                    out.append((p, True, bool(re.match(r'^【[\s\S]*】$', p))))
        else:
            out.append((m.group(2), False, True))
        last = m.end()
    if last < len(s):
        plain(s[last:])
    return out


def rpr(bold=False, size=24, font=None, hl=False, latin='Times New Roman'):
    x = '<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>' % (latin, latin, font or BODY, latin)
    if bold:
        x += '<w:b/><w:bCs/>'
    x += '<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (size, size)
    if hl:
        x += '<w:highlight w:val="yellow"/>'
    return '<w:rPr>' + x + '</w:rPr>'


def runs(text, bold=False, size=24, font=None, rpr_fn=None):
    """rpr_fn(bold, highlight) 可替换默认的字体设置（模板填写时沿用模板字体）。"""
    xml = ''
    for seg, b, hl in inline(text):
        for k, piece in enumerate(seg.split('\n')):
            props = rpr_fn(bold or b, hl) if rpr_fn else rpr(bold or b, size, font, hl)
            xml += ('<w:r>' + props + ('<w:br/>' if k else '')
                    + '<w:t xml:space="preserve">' + esc(piece) + '</w:t></w:r>')
    return xml


def para(content, style=None, jc=None, before=0, after=0, line=360, first=None, left=None, right=None,
         keep=False, num=False, shd=None, lborder=False, sect='', pbb=False, keep_lines=None):
    p = ''
    if style:
        p += '<w:pStyle w:val="%s"/>' % style
    if keep:
        p += '<w:keepNext/>'
    if keep or keep_lines:
        p += '<w:keepLines/>'
    if pbb:
        p += '<w:pageBreakBefore/>'
    if num:
        p += '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    if lborder:
        p += '<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="2F6B4F"/></w:pBdr>'
    if shd:
        p += '<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % shd
    p += '<w:spacing w:before="%d" w:after="%d" w:line="%d" w:lineRule="auto"/>' % (before, after, line)
    if first or left or right:
        p += '<w:ind' + (' w:left="%d"' % left if left else '') + (' w:right="%d"' % right if right else '') + \
             (' w:firstLine="%d"' % first if first else '') + '/>'
    if jc:
        p += '<w:jc w:val="%s"/>' % jc
    return '<w:p><w:pPr>' + p + sect + '</w:pPr>' + content + '</w:p>'


def table(rows, width=None, font=None):
    width = width or W
    n = max(len(r) for r in rows)
    rows = [(list(r) + [''] * n)[:n] for r in rows]
    size = 18 if n >= 8 else 21
    unit = size * 5
    fill_cols = [c for c in range(n) if FILL_HEAD.search(str(rows[0][c]).strip())]
    lens, mins = [], []
    for c in range(n):
        mx, run = 4, 0
        for r in rows:
            mx = max(mx, vis_len(r[c]))
            for t in re.findall(r'[\x21-\x7E\u00B2\u00B3%]+', str(r[c])):
                run = max(run, len(t))
        if c in fill_cols:
            lens.append(40)
            mins.append(3000)
            continue
        lens.append(min(mx, 40))
        mins.append(min(max(min(vis_len(rows[0][c]), 8) * unit + 200, run * unit + 200, 480), 2600))
    tot = float(sum(lens))
    w = [max(mins[c], width * lens[c] / tot) for c in range(n)]
    s = sum(w)
    excess = s - width
    if excess > 0:
        room = sum(max(0, w[c] - mins[c]) for c in range(n))
        w = [w[c] - excess * max(0, w[c] - mins[c]) / room for c in range(n)] if room >= excess else [x * width / s for x in w]
    w = [int(x) for x in w]
    w[-1] += width - sum(w)
    bd = ''.join('<w:%s w:val="single" w:sz="4" w:space="0" w:color="000000"/>' % e
                 for e in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
    x = ('<w:tbl><w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:tblBorders>%s</w:tblBorders><w:tblLayout w:type="fixed"/>'
         '<w:tblCellMar><w:top w:w="50" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="50" w:type="dxa"/>'
         '<w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>' % (width, bd)
         + ''.join('<w:gridCol w:w="%d"/>' % c for c in w) + '</w:tblGrid>')
    for ri, r in enumerate(rows):
        trh = '<w:trHeight w:val="1100" w:hRule="atLeast"/>' if (fill_cols and ri > 0) else ''
        x += '<w:tr><w:trPr><w:cantSplit/>' + trh + ('<w:tblHeader/>' if ri == 0 else '') + '</w:trPr>'
        for ci, cell in enumerate(r):
            x += ('<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>' % w[ci]
                  + ('<w:shd w:val="clear" w:color="auto" w:fill="E3EDE7"/>' if ri == 0 else '')
                  + '<w:vAlign w:val="%s"/></w:tcPr>' % ('top' if (fill_cols and ri > 0) else 'center'))
            for piece in re.split(r'<br\s*/?>', str(cell), flags=re.I):
                x += para(runs(piece, bold=(ri == 0), size=size, font=font), jc='center' if ri == 0 else 'left', line=276)
            x += '</w:tc>'
        x += '</w:tr>'
    return x + '</w:tbl>'


def flow_table(lines, width=None, font=None):
    """工艺流程图：方框+箭头的蛇形表格，返回 (xml, 图注)。"""
    width = width or W
    steps, cap = [], ''
    for ln in lines:
        t = ln.strip()
        if not t:
            continue
        m = re.match(r'^(图注|标题|题注)\s*[:：]\s*(.+)$', t)
        if m:
            cap = m.group(2).strip()
            continue
        for s in re.split(r'\s*(?:→|->|⇒|—>|-->|＞)\s*', t):
            if s.strip():
                steps.append(s.strip())
    if not steps:
        return '', cap
    k = len(steps) if len(steps) <= 5 else 4
    aw = 520
    bw = int((width - (k - 1) * aw) / k)
    cols = []
    for j in range(k):
        cols.append(bw)
        if j < k - 1:
            cols.append(aw)
    cols[-1] += width - sum(cols)
    rows = [steps[i:i + k] for i in range(0, len(steps), k)]
    nob = '<w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/></w:tcBorders>'
    box = ('<w:tcBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="2F6B4F"/><w:left w:val="single" w:sz="8" w:space="0" w:color="2F6B4F"/>'
           '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="2F6B4F"/><w:right w:val="single" w:sz="8" w:space="0" w:color="2F6B4F"/></w:tcBorders>'
           '<w:shd w:val="clear" w:color="auto" w:fill="EAF2EC"/>')

    def cell(wd, text, kind):
        pr = '<w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s<w:vAlign w:val="center"/></w:tcPr>' % (wd, box if kind == 'box' else nob)
        size = 21 if kind == 'box' else 24
        return '<w:tc>' + pr + para(runs(text, size=size, font=font, bold=(kind != 'box')) if text else '', jc='center', line=240) + '</w:tc>'

    x = ('<w:tbl><w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/>'
         '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="60" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/>'
         '<w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>' % width
         + ''.join('<w:gridCol w:w="%d"/>' % c for c in cols) + '</w:tblGrid>')
    for r, items in enumerate(rows):
        slots = [''] * k
        rev = r % 2 == 1
        for j, it in enumerate(items):
            slots[(k - 1 - j) if rev else j] = it
        x += '<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="620" w:hRule="atLeast"/></w:trPr>'
        for j in range(k):
            x += cell(cols[2 * j], slots[j], 'box' if slots[j] else 'none')
            if j < k - 1:
                arrow = ('←' if rev else '→') if (slots[j] and slots[j + 1]) else ''
                x += cell(cols[2 * j + 1], arrow, 'arrow')
        x += '</w:tr>'
        if r < len(rows) - 1:
            pos = 0 if rev else k - 1
            x += '<w:tr><w:trPr><w:cantSplit/></w:trPr>'
            for j in range(k):
                x += cell(cols[2 * j], '↓' if j == pos else '', 'arrow')
                if j < k - 1:
                    x += cell(cols[2 * j + 1], '', 'arrow')
            x += '</w:tr>'
    return x + '</w:tbl>', cap


def caption_para(text, font=None, pbb=False):
    if not text:
        return ''
    if re.match(r'^（第\d+页', text):              # 多页材料的页序：小号灰字，不抢眼
        r = ('<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="%s" w:cs="Times New Roman"/>'
             '<w:color w:val="7F7F7F"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>') % (font or BODY, esc(text))
        return para(r, jc='center', before=0, after=0, line=240, keep_lines=True, pbb=pbb)
    return para(runs(text, size=21, font=font), jc='center', before=40, after=160, line=276, keep_lines=True, pbb=pbb)


def image_block(ctx, items, font=None, pbb=False):
    """把一行图片渲染成 Word：一张→居中图+图注；多张→无框表格并排。"""
    tw = ctx.cur_w() * EMU_PER_TWIP
    th = ctx.cur_h() * EMU_PER_TWIP
    full_h = int(th - 1.8 * EMU_PER_CM)                 # 留出标题或页序说明的位置
    out = []
    if len(items) == 1:
        alt, path, at = items[0]
        if at.get('整页') or at.get('横版') or at.get('full'):
            mw, mh = tw, full_h
        elif at.get('半页') or at.get('half'):
            mw, mh = tw, int(min(10.6 * EMU_PER_CM, full_h / 2.0 - 0.5 * EMU_PER_CM))
        else:
            mw, mh = tw, int(min(12 * EMU_PER_CM, full_h))
        wv = at.get('宽') or at.get('width')
        if wv:
            mm = re.match(r'^([\d.]+)\s*(cm|厘米|%)?$', str(wv))
            if mm:
                v = float(mm.group(1))
                mw = int(min(tw, tw * v / 100.0 if mm.group(2) == '%' else v * EMU_PER_CM))
                mh = full_h
        r, note = image_run(ctx, path, mw, mh, alt)
        if r:
            out.append(para(r, jc='center', before=120, after=40, line=240, keep=bool(alt), pbb=pbb))
            if alt:
                out.append(caption_para(alt, font))
        else:
            out.append(para(runs(note + ('　' + alt if alt else ''), size=21, font=font), jc='center', before=120, after=120, pbb=pbb))
        return out
    cols = 3 if any(a.get('三列') for _, _, a in items) else 2
    cw = int(ctx.cur_w() / cols)
    mw = (cw - 240) * EMU_PER_TWIP
    mh = int((6.0 if cols == 3 else 8.0) * EMU_PER_CM)
    nob = '<w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/></w:tcBorders>'
    x = ('<w:tbl><w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/>'
         '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/>'
         '<w:right w:w="120" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>' % (cw * cols)
         + ''.join('<w:gridCol w:w="%d"/>' % cw for _ in range(cols)) + '</w:tblGrid>')
    for i in range(0, len(items), cols):
        x += '<w:tr><w:trPr><w:cantSplit/></w:trPr>'
        for j in range(cols):
            x += '<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s<w:vAlign w:val="top"/></w:tcPr>' % (cw, nob)
            if i + j < len(items):
                alt, path, _ = items[i + j]
                r, note = image_run(ctx, path, mw, mh, alt)
                x += para(r if r else runs(note, size=21, font=font), jc='center', line=240, after=40)
                x += para(runs(alt, size=20, font=font), jc='center', line=260, after=80) if alt else ''
            else:
                x += para('')
            x += '</w:tc>'
        x += '</w:tr>'
    x += '</w:tbl>'
    if pbb:
        out.append(para('<w:r><w:br w:type="page"/></w:r>', line=240))
    out.append(x)
    out.append(para('', after=80, line=240))
    return out


def toc_xml(font=None):
    title = para('<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="%s" w:cs="Times New Roman"/>'
                 '<w:b/><w:bCs/><w:spacing w:val="600"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr><w:t>目录</w:t></w:r>' % HEAD,
                 jc='center', before=240, after=240, keep=True)
    fld = ('<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>'
           '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
           '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
           + runs('（目录页码待更新：Word 打开时提示"更新域"请点"是"，或右键此处→更新域→更新整个目录；WPS：引用→更新目录）',
                  size=21, font=font)
           + '<w:r><w:fldChar w:fldCharType="end"/></w:r>')
    return [title, para(fld, line=360), para('<w:r><w:br w:type="page"/></w:r>', line=240)]


def is_chapter(t):
    return bool(re.match(r'^[一二三四五六七八九十]+[、.．]', t) or re.match(r'^第[一二三四五六七八九十\d]+[章节部分步段]', t)
                or re.match(r'^[（(][一二三四五六七八九十\d]+[)）]', t) or re.match(r'^\d', t))


def render_blocks(blocks, ctx, font=None, hr_break=False):
    body = []
    cfg = {1: (32, HEAD, 360, 240), 2: (28, HEAD, 300, 160), 3: (24, KAI, 240, 120), 4: (24, BODY, 200, 100)}
    if ctx.layout == '附件':                       # 附件：标题统一黑体，紧凑大方
        cfg.update({2: (32, HEAD, 0, 240), 3: (28, HEAD, 0, 160)})
    pending_pb = False
    after_sect = False
    for b in blocks:
        kind = b[0]
        if kind == 'pb':
            pending_pb = True
            continue
        if kind == 'layout':
            continue
        if kind == 'land':
            if b[1] and not ctx.landscape:
                body.append('<<SECT:P>>')
                ctx.landscape = True
            elif not b[1] and ctx.landscape:
                body.append('<<SECT:L>>')
                ctx.landscape = False
            pending_pb, after_sect = False, True
            continue
        pbb, pending_pb = (pending_pb and not after_sect), False
        after_sect = False
        if kind == 'h':
            lv = min(b[1], 4)
            size, hfont, bf, af = cfg[lv]
            center = lv == 1 and not is_chapter(b[2])
            body.append(para(runs(b[2], bold=True, size=size, font=hfont), style='Heading%d' % lv,
                             jc='center' if center else 'left', before=bf, after=af, keep=True, pbb=pbb))
        elif kind == 'p':
            body.append(para(runs(b[1], font=font), jc='both', first=480, pbb=pbb))
        elif kind == 'cap':
            body.append(para(runs(b[1], bold=True, size=21, font=font), jc='center', before=120, after=80, line=276,
                             keep=b[1].startswith('表'), pbb=pbb))
        elif kind == 'ul':
            body += [para(runs(it, font=font), num=True, pbb=(pbb and k == 0)) for k, it in enumerate(b[1])]
        elif kind == 'quote':
            body += [para(runs(ln, size=22, font=font), before=60, after=60, line=320, left=240, right=120, lborder=True,
                          shd='EEF4F0', pbb=(pbb and k == 0)) for k, ln in enumerate(b[1])]
        elif kind == 'code':
            for k, ln in enumerate(b[1]):
                body.append(para('<w:r>' + rpr(size=20, latin='Consolas', font=font) + '<w:t xml:space="preserve">' + esc(ln or ' ')
                                 + '</w:t></w:r>', line=276, left=120, right=120, shd='F2F2F2', pbb=(pbb and k == 0)))
            body.append(para(''))
        elif kind == 'table':
            if pbb:
                body.append(para('<w:r><w:br w:type="page"/></w:r>', line=240))
            body.append(table(b[1], ctx.text_width, font))
            body.append(para('', after=120))
        elif kind == 'flow':
            if pbb:
                body.append(para('<w:r><w:br w:type="page"/></w:r>', line=240))
            x, cap = flow_table(b[1], ctx.text_width, font)
            if x:
                body.append(para('', line=240, after=60))
                body.append(x)
                body.append(caption_para(cap, font) if cap else para('', after=120))
        elif kind == 'img':
            body += image_block(ctx, b[1], font, pbb=pbb)
        elif kind == 'toc':
            ctx.has_toc = True
            body += toc_xml(font)
        elif kind == 'hr' and hr_break:
            body.append(para('<w:r><w:br w:type="page"/></w:r>'))
    return body


def build_document(md, cover=False, hr_break=False, ctx=None):
    ctx = ctx or Ctx()
    blocks = parse(md)
    cov, start = [], 0
    if cover and blocks and blocks[0][0] == 'h' and blocks[0][1] == 1:
        cov.append(para(runs(blocks[0][2], bold=True, size=52, font=HEAD), jc='center', before=3000, after=1400))
        j = 1
        while j < len(blocks) and blocks[j][0] == 'p':
            cov.append(para(runs(blocks[j][1], size=32, font='仿宋'), jc='center', before=200, after=200))
            j += 1
        start = j
    body = render_blocks(blocks[start:], ctx, hr_break=hr_break)
    if ctx.landscape:
        body.append('<<SECT:L>>')
        ctx.landscape = False
    if not body:
        body.append(para(''))

    def pgxml(land):
        t, bt, l, r = ctx.margins
        sz = ('<w:pgSz w:w="%d" w:h="%d" w:orient="landscape"/>' % (PAGE_H, PAGE_W)) if land else ('<w:pgSz w:w="%d" w:h="%d"/>' % (PAGE_W, PAGE_H))
        return sz + ('<w:pgMar w:top="%d" w:right="%d" w:bottom="%d" w:left="%d" w:header="720" w:footer="720" w:gutter="0"/>' % (t, r, bt, l))

    def sect(land, first):
        return ('<w:sectPr><w:footerReference w:type="default" r:id="rId4"/>' + pgxml(land)
                + ('<w:pgNumType w:start="1"/>' if first else '') + '<w:cols w:space="425"/></w:sectPr>')
    while body and body[-1] == '<<SECT:P>>':
        body.pop()
    final_land = False
    if body and body[-1] == '<<SECT:L>>':
        body.pop()
        final_land = True
    xml_body, first = [], True
    for x in body:
        if x in ('<<SECT:P>>', '<<SECT:L>>'):
            xml_body.append(para('', sect=sect(x == '<<SECT:L>>', first), line=240))
            first = False
        else:
            xml_body.append(x)
    xml = ''
    if cov:
        xml += ''.join(cov) + para('', sect='<w:sectPr>' + pgxml(False) + '<w:cols w:space="425"/></w:sectPr>')
    xml += ''.join(xml_body)
    xml += sect(final_land, first)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ' + NS + '><w:body>' + xml
            + '</w:body></w:document>'), blocks


def styles_xml():
    def hs(i, name, size, font, bf, af):
        return ('<w:style w:type="paragraph" w:styleId="Heading%d"><w:name w:val="%s"/><w:basedOn w:val="Normal"/>'
                '<w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="%d" w:after="%d"/>'
                '<w:outlineLvl w:val="%d"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
                'w:eastAsia="%s" w:cs="Times New Roman"/><w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="%d"/>'
                '<w:szCs w:val="%d"/></w:rPr></w:style>') % (i, name, bf, af, i - 1, font, size, size)

    def toc(i, ind):
        return ('<w:style w:type="paragraph" w:styleId="TOC%d"><w:name w:val="toc %d"/><w:basedOn w:val="Normal"/>'
                '<w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="%d"/></w:tabs>'
                '<w:spacing w:before="60" w:after="60"/><w:ind w:left="%d"/></w:pPr></w:style>') % (i, i, W, ind)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="%s" '
            'w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr>'
            '</w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
            '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
            % BODY + hs(1, 'heading 1', 32, HEAD, 360, 240) + hs(2, 'heading 2', 28, HEAD, 300, 160)
            + hs(3, 'heading 3', 24, KAI, 240, 120) + hs(4, 'heading 4', 24, BODY, 200, 100)
            + toc(1, 0) + toc(2, 420) + toc(3, 840) + '</w:styles>')


def write_docx(path, doc_xml, title, ctx=None):
    ctx = ctx or Ctx()
    W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    PR = 'http://schemas.openxmlformats.org/package/2006/relationships'
    exts = sorted(set(m[2] for m in ctx.media))
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          + ''.join('<Default Extension="%s" ContentType="image/%s"/>' % (e, e) for e in exts)
          + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
          '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
          '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
          '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
          '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
          '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%s/officeDocument" Target="word/document.xml"/>'
            '<Relationship Id="rId2" Type="%s/metadata/core-properties" Target="docProps/core.xml"/>'
            '<Relationship Id="rId3" Type="%s/extended-properties" Target="docProps/app.xml"/></Relationships>') % (PR, R, PR, R)
    drels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
             '<Relationship Id="rId1" Type="%s/styles" Target="styles.xml"/><Relationship Id="rId2" Type="%s/numbering" Target="numbering.xml"/>'
             '<Relationship Id="rId3" Type="%s/settings" Target="settings.xml"/><Relationship Id="rId4" Type="%s/footer" Target="footer1.xml"/>'
             % (PR, R, R, R, R)
             + ''.join('<Relationship Id="%s" Type="%s/image" Target="%s"/>' % (m[3], R, m[0]) for m in ctx.media)
             + '</Relationships>')
    numbering = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="%s"><w:abstractNum w:abstractNumId="0">'
                 '<w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
                 '<w:lvlText w:val="\u2022"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="600" w:hanging="300"/></w:pPr></w:lvl>'
                 '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>') % W_NS
    settings = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="%s"><w:defaultTabStop w:val="420"/>'
                '<w:characterSpacingControl w:val="compressPunctuation"/>'
                + ('<w:updateFields w:val="true"/>' if ctx.has_toc else '')
                + '<w:compat><w:compatSetting w:name="compatibilityMode" '
                'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat><w:doNotAutoCompressPictures/></w:settings>') % W_NS
    fr = rpr(size=21)
    footer = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ' + NS + '><w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
              '<w:r>' + fr + '<w:t xml:space="preserve">— </w:t></w:r><w:r>' + fr + '<w:fldChar w:fldCharType="begin"/></w:r>'
              '<w:r>' + fr + '<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r>' + fr + '<w:fldChar w:fldCharType="separate"/></w:r>'
              '<w:r>' + fr + '<w:t>1</w:t></w:r><w:r>' + fr + '<w:fldChar w:fldCharType="end"/></w:r>'
              '<w:r>' + fr + '<w:t xml:space="preserve"> —</w:t></w:r></w:p></w:ftr>')
    now = datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
    core = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties '
            'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" '
            'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>%s</dc:title>'
            '<dc:creator>申报书排版脚本</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created>'
            '<dcterms:modified xsi:type="dcterms:W3CDTF">%s</dcterms:modified></cp:coreProperties>') % (esc(title), now, now)
    app = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties '
           'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>md2docx</Application></Properties>')
    tmp = path + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in (('[Content_Types].xml', ct), ('_rels/.rels', rels), ('word/document.xml', doc_xml),
                           ('word/_rels/document.xml.rels', drels), ('word/styles.xml', styles_xml()), ('word/numbering.xml', numbering),
                           ('word/settings.xml', settings), ('word/footer1.xml', footer), ('docProps/core.xml', core),
                           ('docProps/app.xml', app)):
            z.writestr(name, data.encode('utf-8'))
        for target, abspath, ext, rid in ctx.media:
            z.write(abspath, 'word/' + target, compress_type=zipfile.ZIP_STORED)
    os.replace(tmp, path)


def convert(md_text, out_path, cover=False, replace=None, font='宋体', keep_chat=False, title='', base_dir=None, layout=None):
    global BODY
    BODY = font or '宋体'
    ctx = Ctx(base_dir=base_dir)
    md = md_text if keep_chat else clean_chat(md_text)
    md = expand_includes(md, ctx.base_dir, ctx)
    md = apply_replacements(md, replace)
    if layout:
        md = '<!-- 版式: %s -->\n' % layout + md
    doc_xml, blocks = build_document(md, cover=cover, ctx=ctx)
    write_docx(out_path, doc_xml, title or os.path.splitext(os.path.basename(out_path))[0], ctx)
    todo, est, ver = count_marks(md)
    return {'headings': sum(1 for b in blocks if b[0] == 'h'), 'tables': sum(1 for b in blocks if b[0] == 'table'),
            'todo': todo, 'estimate': est, 'verify': ver, 'placeholders_left': len(find_placeholders(md)), 'images': ctx.images,
            'images_missing': ctx.missing, 'size_mb': os.path.getsize(out_path) / 1048576.0, 'warnings': ctx.warnings,
            'toc': ctx.has_toc}


def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    global print
    _p = print

    def print(*a):
        try:
            _p(*a)
        except (BrokenPipeError, OSError):
            pass
    ap = argparse.ArgumentParser(description='Markdown 转 Word（申报书排版，支持图片）')
    ap.add_argument('input')
    ap.add_argument('output')
    ap.add_argument('--cover', action='store_true')
    ap.add_argument('--replace')
    ap.add_argument('--font', default='宋体')
    ap.add_argument('--keep-chat', action='store_true')
    ap.add_argument('--title', default='')
    ap.add_argument('--layout', choices=list(LAYOUTS.keys()))
    a = ap.parse_args()
    with open(a.input, encoding='utf-8-sig') as f:
        text = f.read()
    mapping = None
    if a.replace:
        with open(a.replace, encoding='utf-8-sig') as f:
            mapping = json.load(f)
    out_dir = os.path.dirname(os.path.abspath(a.output))
    if not os.path.isdir(out_dir):
        os.makedirs(out_dir)
    st = convert(text, a.output, a.cover, mapping, a.font, a.keep_chat, a.title,
                 base_dir=os.path.dirname(os.path.abspath(a.input)), layout=a.layout)
    print('已生成：%s｜标题%d个、表格%d张、图片%d张%s｜待补充%d处、待核实%d处、估算%d处、未替换代号%d处（Word里已用黄色标出）｜文件%.1f MB'
          % (a.output, st['headings'], st['tables'], st['images'],
             ('（缺失%d张，已用黄色标出）' % st['images_missing']) if st['images_missing'] else '',
             st['todo'], st['verify'], st['estimate'], st['placeholders_left'], st['size_mb']))
    if st['todo'] or st['verify'] or st['estimate']:
        print('提醒：本文件是初稿，仅供参考。黄色标出的【待补充】【待核实】【估算】须由企业逐项核实、修改并删除标记后才能提交。')
    if st['toc']:
        print('提示：文件里有目录，Word打开时提示"更新域"请点"是"；WPS请点"引用→更新目录"。')
    if st['size_mb'] > 30:
        print('提示：文件超过30MB，上传或邮件可能受限。可把图片清晰度调低后重新生成（evidence.py build 加 --dpi 120 --quality 70）。')
    for w in st['warnings']:
        print('提醒：' + w)


if __name__ == '__main__':
    main()
