#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
悠米一下·按模板填写 Word（保留模板原有格式）  v1.0   只用 Python 标准库
  python template_fill.py inspect 模板.docx [--out 模板结构.md]
      列出模板里的每一段（段1、段2…）和每个表格格子（表1-2-3 = 第1张表第2行第3格），
      并标出哪里是待填的空、勾选框、日期、填写说明。
  python template_fill.py fill 模板.docx 填写稿.md 输出.docx [--replace 替换表.json]
      按填写稿逐项填写，模板原来的字体、表格、封面、页眉页脚都不动。
  python template_fill.py check 文件.docx
      检查还有哪些空没填（下划线、空格子、未勾选、日期、【待补充】）。

填写稿.md 的写法（位置编号从 inspect 的结果里抄）：
  ## 简单填写
  | 位置 | 操作 | 内容 |
  |---|---|---|
  | 表1-1-2 | 填写 | 【企业全称】 |              ← 格子整格改成这段文字（多行用 <br>）
  | 表1-3-2 | 勾选 | 民营 |                    ← 把"□民营"改成"☑民营"（多个用、隔开）
  | 段4 | 填空 | 【企业全称】 |                  ← 填进这段里第1个下划线/空括号；第2个空写 段4#2
  | 段5 | 替换 | 20  年  月  日 → 2027年3月20日 |   ← 把原文换成新文字（原文要和模板一致）
  | 段9 | 追加 | （已附） |                      ← 加在这段末尾
  | 段30 | 删除 | |                             ← 删掉这一段（如不需要的说明文字）
  | 表4-13 | 删除 | |                           ← 删掉表4的第13行（多余的空行；从下往上写更直观）
  ## 正文
  ### 段12 替换为                                ← 用下面的正文替换"段12"（常用于替换填写说明）
  （可写多段，支持 | 表格 |、![图注](图片路径)、```流程```；小标题写成"（一）……"单独一行）
  ### 段20 之后插入
  ### 表2-5-2 填写为                             ← 多段正文填进一个格子
"""
import argparse
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import md2docx  # noqa: E402

WN = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
RN = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
XML_NS = 'http://www.w3.org/XML/1998/namespace'
EMPTY_BOX = '□☐'
INSTR = re.compile(r'^[（(]?\s*(主要介绍|主要描述|主要说明|简要介绍|描述|说明|介绍|列出|梳理|对照|依据|根据|填写|请填写|请简要|包括但不限于|包括|应包含|至少应包含|不超过|限\d|按照)')
DATE_BLANK = re.compile(r'(?:20|２０)?[ \u3000]*[ \u3000]年[ \u3000]+月[ \u3000]+日|[ \u3000]{2,}年[ \u3000]*月[ \u3000]*日')
SYM_CHECK = {('wingdings 2', 'A3'): '52', ('wingdings 2', 'F0A3'): 'F052', ('wingdings 2', '2A'): '52',
             ('wingdings 2', 'F02A'): 'F052', ('wingdings', 'A8'): 'FE', ('wingdings', 'F0A8'): 'F0FE',
             ('wingdings', '6F'): 'FE', ('wingdings', 'F06F'): 'F0FE'}


def q(tag):
    return '{%s}%s' % (WN, tag)


def say(*a):
    try:
        print(*a)
        sys.stdout.flush()
    except (BrokenPipeError, OSError):
        pass


# ------------------------------------------------------------------ 读写 docx
class Pkg(object):
    def __init__(self, path):
        self.path = path
        self.z = zipfile.ZipFile(path)
        self.names = self.z.namelist()
        self.doc_xml = self.z.read('word/document.xml').decode('utf-8')
        for pfx, uri in re.findall(r'xmlns:([A-Za-z0-9_]+)="([^"]+)"', self.doc_xml):
            try:
                ET.register_namespace(pfx, uri)
            except ValueError:
                pass
        self.root = ET.fromstring(self.doc_xml)
        self.body = self.root.find(q('body'))
        self.parent = {c: p for p in self.root.iter() for c in p}
        self.styles = self._styles()
        self.new_media = []

    def _styles(self):
        out = {}
        if 'word/styles.xml' not in self.names:
            return out
        try:
            sr = ET.fromstring(self.z.read('word/styles.xml'))
            for s in sr.findall(q('style')):
                sid = s.get(q('styleId'))
                nm = s.find(q('name'))
                ol = s.find(q('pPr') + '/' + q('outlineLvl'))
                out[sid] = {'name': nm.get(q('val')) if nm is not None else sid, 'heading': ol is not None or
                            bool(re.search(r'heading|标题', (nm.get(q('val')) if nm is not None else sid) or '', re.I))}
        except Exception:
            pass
        return out

    def reparent(self):
        self.parent = {c: p for p in self.root.iter() for c in p}

    def blocks(self):
        out = []

        def walk(c):
            for el in list(c):
                if el.tag == q('p'):
                    out.append(('p', el))
                elif el.tag == q('tbl'):
                    out.append(('t', el))
                elif el.tag in (q('sdt'),):
                    sc = el.find(q('sdtContent'))
                    if sc is not None:
                        walk(sc)
                elif el.tag == q('customXml'):
                    walk(el)
        walk(self.body)
        return out

    def paragraphs(self):
        return [el for k, el in self.blocks() if k == 'p']

    def tables(self):
        return list(self.root.iter(q('tbl')))

    def text_width(self):
        sp = None
        for sp in self.root.iter(q('sectPr')):
            pass
        try:
            w = int(sp.find(q('pgSz')).get(q('w')))
            m = sp.find(q('pgMar'))
            return w - int(m.get(q('left'))) - int(m.get(q('right')))
        except Exception:
            return md2docx.W

    def serialize(self):
        body = ET.tostring(self.root, encoding='unicode')
        m_new = re.match(r'<([A-Za-z0-9_]+:)?document\b[^>]*>', body)
        m_old = re.search(r'<([A-Za-z0-9_]+:)?document\b[^>]*>', self.doc_xml)
        decl = {}
        for src in (m_old.group(0), m_new.group(0)):
            for pfx, uri in re.findall(r'xmlns:([A-Za-z0-9_]+)="([^"]+)"', src):
                decl.setdefault(pfx, uri)
        other = re.sub(r'\s+xmlns(:[A-Za-z0-9_]+)?="[^"]*"', '', m_old.group(0))
        cut = other.find(' ') if ' ' in other else len(other) - 1
        tag = other[:cut] + ''.join(' xmlns:%s="%s"' % (p, u) for p, u in decl.items()) + other[cut:]
        body = body.replace(m_new.group(0), tag, 1)
        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + body

    def save(self, out_path, replace=None):
        xml = self.serialize()
        if replace:
            for k, v in replace.items():
                v = str(v or '').strip()
                if v:
                    xml = xml.replace(md2docx.esc(k), md2docx.esc(v))
        ET.fromstring(xml.encode('utf-8'))           # 确认格式正确，坏文件不输出
        rels = self.z.read('word/_rels/document.xml.rels').decode('utf-8')
        ct = self.z.read('[Content_Types].xml').decode('utf-8')
        if self.new_media:
            add = ''.join('<Relationship Id="%s" Type="%s/image" Target="%s"/>' % (rid, RN, tgt)
                          for tgt, ap, ext, rid in self.new_media)
            rels = rels.replace('</Relationships>', add + '</Relationships>')
            for ext in sorted(set(m[2] for m in self.new_media)):
                if not re.search(r'<Default[^>]+Extension="%s"' % ext, ct, re.I):
                    ct = ct.replace('</Types>', '<Default Extension="%s" ContentType="image/%s"/></Types>' % (ext, ext))
        tmp = out_path + '.tmp'
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
            for info in self.z.infolist():
                if info.filename == 'word/document.xml':
                    zo.writestr(info, xml.encode('utf-8'))
                elif info.filename == 'word/_rels/document.xml.rels':
                    zo.writestr(info, rels.encode('utf-8'))
                elif info.filename == '[Content_Types].xml':
                    zo.writestr(info, ct.encode('utf-8'))
                elif info.filename.endswith('/'):
                    continue
                else:
                    zo.writestr(info, self.z.read(info.filename))
            for tgt, ap, ext, rid in self.new_media:
                zo.write(ap, 'word/' + tgt, compress_type=zipfile.ZIP_STORED)
        os.replace(tmp, out_path)

    def max_rid(self):
        rels = self.z.read('word/_rels/document.xml.rels').decode('utf-8')
        ids = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels)]
        return max(ids) if ids else 0

    def max_docpr(self):
        ids = [int(x) for x in re.findall(r'<[A-Za-z0-9]+:docPr[^>]*\sid="(\d+)"', self.doc_xml)]
        return max(ids) if ids else 0


# ------------------------------------------------------------------ 文字工具
def ptext(el):
    s = []
    for x in el.iter():
        if x.tag == q('t'):
            s.append(x.text or '')
        elif x.tag == q('tab'):
            s.append('\t')
        elif x.tag == q('sym'):
            s.append(sym_char(x))
    return ''.join(s)


def sym_char(x):
    font = (x.get(q('font')) or '').lower()
    ch = (x.get(q('char')) or '').upper()
    if (font, ch) in SYM_CHECK:
        return '□'
    if (font, ch) in [(f, c) for (f, _), c in SYM_CHECK.items()] or ch in ('F052', '52', 'F0FE', 'FE'):
        return '☑'
    return ''


def cell_text(tc):
    return '\n'.join(ptext(p) for p in tc.findall(q('p'))).strip()


def tvals(el):
    return [t for t in el.iter(q('t'))]


def set_text(t, s):
    t.text = s
    if s and (s[0] in ' \u3000' or s[-1] in ' \u3000'):
        t.set('{%s}space' % XML_NS, 'preserve')
    else:
        t.set('{%s}space' % XML_NS, 'preserve')


def replace_span(ts, start, end, new):
    pos = 0
    first = True
    for t in ts:
        txt = t.text or ''
        a, b = pos, pos + len(txt)
        pos = b
        if b <= start or a >= end:
            if a == b == start and first and start == end:
                pass
            continue
        s0 = max(start, a) - a
        e0 = min(end, b) - a
        if first:
            set_text(t, txt[:s0] + new + txt[e0:])
            first = False
        else:
            set_text(t, txt[:s0] + txt[e0:])
    return not first


def run_of(pkg, t):
    r = pkg.parent.get(t)
    return r if r is not None and r.tag == q('r') else None


def is_underlined(pkg, t):
    r = run_of(pkg, t)
    if r is None:
        return False
    u = r.find(q('rPr') + '/' + q('u'))
    return u is not None and (u.get(q('val')) or 'single') != 'none'


def run_font(pkg, t):
    r = run_of(pkg, t)
    if r is None:
        return ''
    f = r.find(q('rPr') + '/' + q('rFonts'))
    if f is None:
        return ''
    return (f.get(q('ascii')) or f.get(q('hAnsi')) or f.get(q('eastAsia')) or '').lower()


def blanks(pkg, el):
    ts = tvals(el)
    full = ''.join(t.text or '' for t in ts)
    c = []
    for m in re.finditer(r'[_＿]{2,}', full):
        c.append((m.start(), m.end(), 'line'))
    for m in re.finditer(r'[（(][ \u3000]*[)）]', full):
        c.append((m.start(), m.end(), 'paren'))
    pos = 0
    run_start = None
    for t in ts:
        txt = t.text or ''
        if txt and not txt.strip(' \u3000\xa0') and is_underlined(pkg, t):
            if run_start is None:
                run_start = pos
            run_end = pos + len(txt)
        else:
            if run_start is not None:
                c.append((run_start, run_end, 'uline'))
                run_start = None
        pos += len(txt)
    if run_start is not None:
        c.append((run_start, run_end, 'uline'))
    c.sort()
    merged = []
    for s, e, k in c:
        if merged and s < merged[-1][1]:
            continue
        merged.append((s, e, k))
    return ts, full, merged


# ------------------------------------------------------------------ inspect
def classify_para(pkg, p, txt):
    st = p.find(q('pPr') + '/' + q('pStyle'))
    sid = st.get(q('val')) if st is not None else ''
    tags = []
    if not txt.strip():
        if p.find('.//' + q('sectPr')) is not None:
            return '（分节）'
        if p.find('.//' + q('drawing')) is not None:
            return '图片'
        return '（空行）'
    if pkg.styles.get(sid, {}).get('heading') or re.match(r'^[一二三四五六七八九十]+[、.．]\S{1,30}$', txt.strip()) \
            or re.match(r'^[（(][一二三四五六七八九十]+[)）]\S{1,30}$', txt.strip()):
        tags.append('标题')
    _, _, bl = blanks(pkg, p)
    if bl:
        tags.append('有%d处空（用"填空"）' % len(bl))
    if DATE_BLANK.search(txt):
        tags.append('日期待填（用"替换"）')
    if re.search('[%s]' % EMPTY_BOX, txt):
        tags.append('勾选项（用"勾选"）')
    if INSTR.match(txt.strip()) and len(txt) > 8:
        tags.append('像填写说明（用"替换为"写正文，或"删除"）')
    if re.search(r'[:：]\s*$', txt) and not bl:
        tags.append('冒号后待填（用"填空"）')
    return '；'.join(tags)


def classify_cell(tc, txt, prev_txt):
    if tc.find('.//' + q('tbl')) is not None:
        return '（格子里套了一张表，按里面的表填）'
    vm = tc.find(q('tcPr') + '/' + q('vMerge'))
    if vm is not None and (vm.get(q('val')) or 'continue') == 'continue':
        return '（与上格合并，不用填）'
    t = txt.strip()
    if not t or not t.strip('_＿ \u3000'):
        return '待填' + ('（%s）' % prev_txt[:12] if prev_txt else '')
    if re.search('[%s]' % EMPTY_BOX, t):
        return '勾选项'
    if INSTR.match(t) or re.match(r'^[（(].{4,}[)）]$', t):
        return '说明文字（用"填写"覆盖）'
    if re.search(r'[_＿]{2,}', t):
        return '有空（用"填空"）'
    if len(t) <= 16 and not re.search(r'[。；;]$', t):
        return '标签'
    return '已有内容'


def cmd_inspect(a):
    pkg = Pkg(a.template)
    L = ['# 模板结构：%s' % os.path.basename(a.template), '',
         '说明：位置编号给"填写稿"用。段N=正文第N段；表N-行-格=第N张表第几行第几格（从1数）。'
         '"判断"一栏是脚本的猜测，以你看到的模板为准。', '', '## 段落', '', '| 位置 | 内容（前80字） | 判断 |', '|---|---|---|']
    for i, p in enumerate(pkg.paragraphs(), 1):
        txt = ptext(p).replace('\n', ' ').replace('|', '｜')
        L.append('| 段%d | %s | %s |' % (i, txt[:80] + ('…' if len(txt) > 80 else ''), classify_para(pkg, p, txt)))
    L += ['', '## 表格', '']
    for ti, tb in enumerate(pkg.tables(), 1):
        rows = tb.findall(q('tr'))
        ncol = max([len(r.findall(q('tc'))) for r in rows] or [0])
        nested = pkg.parent.get(tb) is not None and pkg.parent.get(tb).tag == q('tc')
        L += ['### 表%d（%d行×最多%d格%s）' % (ti, len(rows), ncol, '，嵌在别的表格里' if nested else ''), '',
              '| 位置 | 内容 | 判断 |', '|---|---|---|']
        for ri, r in enumerate(rows, 1):
            prev = ''
            for ci, tc in enumerate(r.findall(q('tc')), 1):
                txt = cell_text(tc).replace('\n', ' ').replace('|', '｜')
                L.append('| 表%d-%d-%d | %s | %s |' % (ti, ri, ci, (txt[:60] + ('…' if len(txt) > 60 else '')) or '（空）',
                                                       classify_cell(tc, txt, prev)))
                prev = txt
        L.append('')
    out = a.out or os.path.splitext(a.template)[0] + '_模板结构.md'
    with open(out, 'w', encoding='utf-8') as f:
        f.write('\n'.join(L) + '\n')
    say('模板结构已写入：%s（%d段、%d张表）' % (out, len(pkg.paragraphs()), len(pkg.tables())))
    return 0


# ------------------------------------------------------------------ 填写稿解析
LOC = re.compile(r'^(?:段|P|p)\s*(\d+)(?:\s*#\s*(\d+))?$|^(?:表|T|t)\s*(\d+)(?:-(\d+)(?:-(\d+))?)?(?:\s*#\s*(\d+))?$')
BLOCK_OPS = ('替换为', '之后插入', '之前插入', '填写为')


def parse_loc(s):
    m = LOC.match(s.strip().replace(' ', ''))
    if not m:
        return None
    if m.group(1):
        return ('p', int(m.group(1)), int(m.group(2) or 1))
    if m.group(4) and m.group(5):
        return ('c', int(m.group(3)), int(m.group(4)), int(m.group(5)), int(m.group(6) or 1))
    if m.group(4):
        return ('r', int(m.group(3)), int(m.group(4)))
    return ('t', int(m.group(3)))


def parse_spec(path):
    with open(path, encoding='utf-8-sig') as f:
        L = f.read().replace('\r\n', '\n').split('\n')
    simple, blocks = [], []
    i = 0
    while i < len(L):
        t = L[i].strip()
        m = re.match(r'^###\s+(\S+)\s*(替换为|之后插入|之前插入|填写为)\s*$', t)
        if m:
            buf = []
            i += 1
            while i < len(L) and not re.match(r'^#{2,3}\s', L[i].strip()):
                buf.append(L[i])
                i += 1
            blocks.append((m.group(1), m.group(2), '\n'.join(buf).strip('\n')))
            continue
        if '|' in t and i + 1 < len(L) and md2docx.is_sep(L[i + 1]):
            head = md2docx.split_row(t)
            if '位置' in head and '操作' in head:
                ip, io_, ic = head.index('位置'), head.index('操作'), (head.index('内容') if '内容' in head else None)
                i += 2
                while i < len(L) and L[i].strip() and '|' in L[i]:
                    r = md2docx.split_row(L[i])
                    if len(r) > max(ip, io_):
                        simple.append((r[ip].strip(), r[io_].strip(), (r[ic].strip() if ic is not None and ic < len(r) else '')))
                    i += 1
                continue
        i += 1
    return simple, blocks


# ------------------------------------------------------------------ 渲染 Markdown 为模板风格的 Word 片段
class Renderer(object):
    def __init__(self, pkg, base_dir):
        self.pkg = pkg
        self.width = pkg.text_width()
        self.ctx = md2docx.Ctx(base_dir=base_dir, text_width=self.width, rid_start=pkg.max_rid() + 1,
                               docpr_start=pkg.max_docpr() + 10, media_prefix='youmi_img')

    def base(self, p):
        b = {'style': None, 'spacing': {}, 'fonts': {}, 'sz': None, 'lang': {}}
        if p is None:
            return b
        ppr = p.find(q('pPr'))
        if ppr is not None:
            st = ppr.find(q('pStyle'))
            if st is not None and not self.pkg.styles.get(st.get(q('val')), {}).get('heading'):
                b['style'] = st.get(q('val'))
            sp = ppr.find(q('spacing'))
            if sp is not None:
                b['spacing'] = {k.split('}')[-1]: v for k, v in sp.attrib.items()}
        rpr = None
        for r in p.iter(q('r')):
            if r.find(q('t')) is not None and (ptext(r).strip()):
                rpr = r.find(q('rPr'))
                break
        if rpr is None and ppr is not None:
            rpr = ppr.find(q('rPr'))
        if rpr is not None:
            f = rpr.find(q('rFonts'))
            if f is not None:
                b['fonts'] = {k.split('}')[-1]: v for k, v in f.attrib.items() if not k.split('}')[-1].endswith('Theme')}
            sz = rpr.find(q('sz'))
            if sz is not None:
                b['sz'] = sz.get(q('val'))
            lg = rpr.find(q('lang'))
            if lg is not None:
                b['lang'] = {k.split('}')[-1]: v for k, v in lg.attrib.items()}
        return b

    def rpr_fn(self, b, size_override=None):
        def fn(bold, hl):
            x = ''
            if b['fonts']:
                x += '<w:rFonts %s/>' % ' '.join('w:%s="%s"' % (k, md2docx.esc(v)) for k, v in b['fonts'].items())
            if bold:
                x += '<w:b/><w:bCs/>'
            sz = size_override or b['sz']
            if sz:
                x += '<w:sz w:val="%s"/><w:szCs w:val="%s"/>' % (sz, sz)
            if hl:
                x += '<w:highlight w:val="yellow"/>'
            if b['lang']:
                x += '<w:lang %s/>' % ' '.join('w:%s="%s"' % (k, v) for k, v in b['lang'].items())
            return '<w:rPr>' + x + '</w:rPr>' if x else ''
        return fn

    def ppr(self, b, kind='body'):
        x = ''
        if b['style'] and kind != 'center':
            x += '<w:pStyle w:val="%s"/>' % b['style']
        if kind == 'head':
            x += '<w:keepNext/><w:keepLines/>'
        if b['spacing'] and kind != 'image':
            x += '<w:spacing %s/>' % ' '.join('w:%s="%s"' % (k, v) for k, v in b['spacing'].items())
        if kind == 'body':
            sz = int(b['sz'] or 24)
            x += '<w:ind w:firstLine="%d" w:firstLineChars="200"/>' % (sz * 20)
            x += '<w:jc w:val="both"/>'
        elif kind == 'head':
            x += '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="left"/>'
        elif kind == 'center':
            x += '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/>'
        return '<w:pPr>' + x + '</w:pPr>'

    def font_name(self, b):
        return b['fonts'].get('eastAsia') or b['fonts'].get('ascii') or None

    def render(self, md_text, anchor):
        b = self.base(anchor)
        fn = self.rpr_fn(b)
        out = []
        for blk in md2docx.parse(md_text):
            k = blk[0]
            if k == 'p':
                out.append('<w:p>' + self.ppr(b) + md2docx.runs(blk[1], rpr_fn=fn) + '</w:p>')
            elif k == 'h':
                out.append('<w:p>' + self.ppr(b, 'head') + md2docx.runs(blk[2], bold=True, rpr_fn=fn) + '</w:p>')
            elif k == 'cap':
                out.append('<w:p>' + self.ppr(b, 'center') + md2docx.runs(blk[1], bold=True, rpr_fn=self.rpr_fn(b, '21')) + '</w:p>')
            elif k == 'ul':
                for n, it in enumerate(blk[1], 1):
                    out.append('<w:p>' + self.ppr(b) + md2docx.runs('（%d）%s' % (n, it), rpr_fn=fn) + '</w:p>')
            elif k in ('quote', 'code'):
                for ln in blk[1]:
                    out.append('<w:p>' + self.ppr(b) + md2docx.runs(ln, rpr_fn=fn) + '</w:p>')
            elif k == 'table':
                out.append(md2docx.table(blk[1], self.width, self.font_name(b)))
                out.append('<w:p><w:pPr><w:spacing w:before="0" w:after="60" w:line="240" w:lineRule="auto"/></w:pPr></w:p>')
            elif k == 'img':
                out += md2docx.image_block(self.ctx, blk[1], self.font_name(b))
            elif k == 'flow':
                x, cap = md2docx.flow_table(blk[1], self.width, self.font_name(b))
                if x:
                    out.append(x)
                    out.append('<w:p>' + self.ppr(b, 'center') + md2docx.runs(cap or '', rpr_fn=self.rpr_fn(b, '21')) + '</w:p>')
            elif k == 'pb':
                out.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
        return [x for x in out if x]

    def to_elements(self, xml_list):
        wrap = ('<root xmlns:w="%s" xmlns:r="%s" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' % (WN, RN)) + ''.join(xml_list) + '</root>'
        return list(ET.fromstring(wrap.encode('utf-8')))


# ------------------------------------------------------------------ 执行填写
def get_cell(pkg, loc):
    tabs = pkg.tables()
    if loc[1] > len(tabs):
        raise ValueError('没有第%d张表（共%d张）' % (loc[1], len(tabs)))
    rows = tabs[loc[1] - 1].findall(q('tr'))
    if loc[2] > len(rows):
        raise ValueError('表%d没有第%d行（共%d行）' % (loc[1], loc[2], len(rows)))
    cells = rows[loc[2] - 1].findall(q('tc'))
    if loc[3] > len(cells):
        raise ValueError('表%d第%d行没有第%d格（共%d格）' % (loc[1], loc[2], loc[3], len(cells)))
    return cells[loc[3] - 1]


def fill_cell_text(pkg, rd, tc, text, append=False):
    paras = tc.findall(q('p'))
    anchor = paras[0] if paras else None
    if append and paras:
        last = paras[-1]
        b = rd.base(last)
        for e in rd.to_elements(['<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rd.rpr_fn(b)(False, False), md2docx.esc(text))]):
            last.append(e)
        return
    b = rd.base(anchor)
    keep_ppr = anchor.find(q('pPr')) if anchor is not None else None
    for ch in list(tc):
        if ch.tag != q('tcPr'):
            tc.remove(ch)
    pieces = re.split(r'<br\s*/?>|\n', text) or ['']
    for piece in pieces:
        xml = '<w:p>%s%s</w:p>' % (ET.tostring(keep_ppr, encoding='unicode') if keep_ppr is not None else '',
                                    md2docx.runs(piece, rpr_fn=rd.rpr_fn(b)))
        tc.append(rd.to_elements([xml])[0])


def _segs(pkg, el):
    """按顺序列出文字片段和勾选框符号：[(类型, 元素, 文字)]，Wingdings 符号框用 \ue000/\ue001 占位。"""
    out = []
    for x in el.iter():
        if x.tag == q('t'):
            out.append(('t', x, x.text or ''))
        elif x.tag == q('sym'):
            key = ((x.get(q('font')) or '').lower(), (x.get(q('char')) or '').upper())
            out.append(('sym', x, '\ue000' if key in SYM_CHECK else '\ue001'))
    return out


def do_tick(pkg, el, labels):
    ok = []
    for lab in [x.strip() for x in re.split(r'[、,，/]', labels) if x.strip()]:
        segs = _segs(pkg, el)
        full = ''.join(s[2] for s in segs)
        m = re.search('([' + EMPTY_BOX + '\ue000£¨])[ \u3000\xa0]*' + re.escape(lab), full)
        if not m:
            if lab not in full:
                raise ValueError('找不到选项"%s"' % lab)
            raise ValueError('选项"%s"前面没找到勾选框（□）' % lab)
        j = m.start(1)
        pos, seg = 0, None
        for sg in segs:
            if pos <= j < pos + len(sg[2]):
                seg = sg
                break
            pos += len(sg[2])
        ch = full[j]
        if seg[0] == 'sym':
            key = ((seg[1].get(q('font')) or '').lower(), (seg[1].get(q('char')) or '').upper())
            seg[1].set(q('char'), SYM_CHECK[key])
        else:
            t = seg[1]
            off = j - pos
            txt = t.text or ''
            f = run_font(pkg, t)
            if ch in EMPTY_BOX:
                new = '☑'
            elif ch == '£' and 'wingdings 2' in f:
                new = 'R'
            elif ch == '¨' and 'wingdings' in f:
                new = 'þ'
            else:
                raise ValueError('选项"%s"前面的符号不是勾选框' % lab)
            set_text(t, txt[:off] + new + txt[off + 1:])
        ok.append(lab)
    return ok


def do_blank(pkg, el, nth, value):
    ts, full, bl = blanks(pkg, el)
    if len(bl) >= nth:
        s, e, kind = bl[nth - 1]
        new = ('（%s）' % value) if kind == 'paren' else value
        replace_span(ts, s, e, new)
        return
    if nth == 1 and re.search(r'[:：]\s*$', full):
        rd_runs = [r for r in el.iter(q('r')) if r.find(q('t')) is not None]
        last = rd_runs[-1] if rd_runs else None
        rpr = last.find(q('rPr')) if last is not None else None
        r = ET.SubElement(el, q('r'))
        if rpr is not None:
            r.append(ET.fromstring(ET.tostring(rpr)))
        t = ET.SubElement(r, q('t'))
        set_text(t, value)
        return
    raise ValueError('这一处没找到第%d个空（下划线、空括号或冒号结尾）' % nth)


def do_replace(el, spec):
    parts = re.split(r'\s*(?:→|->|=>)\s*', spec, maxsplit=1)
    if len(parts) != 2:
        raise ValueError('替换要写成"原文 → 新文"')
    old, new = parts
    ts = tvals(el)
    full = ''.join(t.text or '' for t in ts)
    idx = full.find(old)
    if idx < 0:
        norm = lambda s: re.sub(r'[ \u3000]+', ' ', s)
        m = re.search(re.escape(norm(old)).replace(r'\ ', r'[ \u3000]+'), full)
        if not m:
            raise ValueError('原文"%s"在这一处找不到（注意空格要一致）' % old)
        replace_span(ts, m.start(), m.end(), new)
        return
    replace_span(ts, idx, idx + len(old), new)


def cmd_fill(a):
    pkg = Pkg(a.template)
    simple, blocks = parse_spec(a.spec)
    rd = Renderer(pkg, os.path.dirname(os.path.abspath(a.spec)))
    paras = pkg.paragraphs()
    tabs = pkg.tables()
    done, fails = [], []

    def resolve(loc_s):
        loc = parse_loc(loc_s)
        if not loc:
            raise ValueError('位置写法不对：%s（应为 段12、段4#2、表1-2-3、表3 或 表3-5（整行，只能删除））' % loc_s)
        if loc[0] == 'p':
            if loc[1] > len(paras):
                raise ValueError('没有第%d段（共%d段）' % (loc[1], len(paras)))
            return loc, paras[loc[1] - 1]
        if loc[0] == 't':
            if loc[1] > len(tabs):
                raise ValueError('没有第%d张表' % loc[1])
            return loc, tabs[loc[1] - 1]
        if loc[0] == 'r':
            if loc[1] > len(tabs):
                raise ValueError('没有第%d张表' % loc[1])
            rows = tabs[loc[1] - 1].findall(q('tr'))
            if loc[2] > len(rows):
                raise ValueError('表%d没有第%d行（共%d行）' % (loc[1], loc[2], len(rows)))
            return loc, rows[loc[2] - 1]
        return loc, get_cell(pkg, loc)
    # 先把所有位置解析成元素，避免前面的修改让编号错位
    todo = []
    for loc_s, op, content in simple:
        try:
            todo.append(('s', loc_s, op, content) + resolve(loc_s))
        except Exception as ex:
            fails.append((loc_s, op, str(ex)))
    for loc_s, op, content in blocks:
        try:
            todo.append(('b', loc_s, op, content) + resolve(loc_s))
        except Exception as ex:
            fails.append((loc_s, op, str(ex)))
    deletions = []
    for kind, loc_s, op, content, loc, el in todo:
        try:
            if kind == 's':
                if op in ('填写', '填入', '写入'):
                    if loc[0] != 'c':
                        raise ValueError('"填写"只用于表格格子；段落请用"填空""替换"或"替换为"')
                    fill_cell_text(pkg, rd, el, content)
                elif op == '追加':
                    if loc[0] == 'c':
                        fill_cell_text(pkg, rd, el, content, append=True)
                    else:
                        b = rd.base(el)
                        for e in rd.to_elements(['<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rd.rpr_fn(b)(False, False), md2docx.esc(content))]):
                            el.append(e)
                elif op == '填空':
                    target = el
                    if loc[0] == 'c':
                        ps = el.findall(q('p'))
                        target = next((p for p in ps if blanks(pkg, p)[2] or re.search(r'[:：]\s*$', ptext(p))), ps[0] if ps else el)
                    do_blank(pkg, target, loc[-1] if loc[0] in ('p', 'c') else 1, content)
                elif op == '替换':
                    do_replace(el, content)
                elif op == '勾选':
                    do_tick(pkg, el, content)
                elif op == '删除':
                    deletions.append(el)
                elif loc[0] == 'r':
                    raise ValueError('整行位置（表T-R）只能用"删除"')
                else:
                    raise ValueError('不认识的操作"%s"（可用：填写、填空、替换、勾选、追加、删除）' % op)
            else:
                xml = rd.render(content, el if loc[0] == 'p' else (el.findall(q('p'))[0] if loc[0] == 'c' and el.findall(q('p')) else None))
                news = rd.to_elements(xml) if xml else []
                if loc[0] == 'c':
                    if op != '填写为':
                        raise ValueError('表格格子请用"填写为"')
                    for ch in list(el):
                        if ch.tag != q('tcPr'):
                            el.remove(ch)
                    for n in news:
                        el.append(n)
                    if not news or news[-1].tag != q('p'):
                        ET.SubElement(el, q('p'))
                else:
                    par = pkg.parent[el]
                    idx = list(par).index(el)
                    if op == '之后插入':
                        idx += 1
                    for k, n in enumerate(news):
                        par.insert(idx + k, n)
                    if op == '替换为':
                        par.remove(el)
                    pkg.reparent()
            done.append((loc_s, op))
        except Exception as ex:
            fails.append((loc_s, op, str(ex)))
    for el in deletions:
        par = pkg.parent.get(el)
        if par is not None and el in list(par):
            par.remove(el)
    pkg.new_media = list(rd.ctx.media)
    mapping = None
    if a.replace:
        with open(a.replace, encoding='utf-8-sig') as f:
            mapping = json.load(f)
    out_dir = os.path.dirname(os.path.abspath(a.output))
    if not os.path.isdir(out_dir):
        os.makedirs(out_dir)
    pkg.save(a.output, mapping)
    say('已生成：%s｜完成%d项、失败%d项、插入图片%d张%s' % (a.output, len(done), len(fails), rd.ctx.images,
                                                ('（缺%d张）' % rd.ctx.missing) if rd.ctx.missing else ''))
    for loc_s, op, msg in fails:
        say('  ✗ %s %s：%s' % (loc_s, op, msg))
    for w in rd.ctx.warnings:
        say('  提醒：' + w)
    left = check_doc(a.output)
    say('漏填检查（位置编号按填好后的文件，插入表格后表号会后移）：%s' % ('没有发现明显漏填。' if not left else '还有%d处，见下：' % len(left)))
    say('提醒：本文件是初稿，仅供参考；【待补充】【待核实】须企业逐项核实、修改并删除标记后才能提交。')
    for x in left[:40]:
        say('  · ' + x)
    return 0 if not fails else 1


# ------------------------------------------------------------------ check
def check_doc(path):
    pkg = Pkg(path)
    out = []
    for i, p in enumerate(pkg.paragraphs(), 1):
        txt = ptext(p)
        _, _, bl = blanks(pkg, p)
        if bl and re.search(r'签字|签名|签章|盖章', txt):
            out.append('段%d 需打印后手工签字/盖章（正常，不用填）：%s' % (i, txt.strip()[:40]))
        elif bl:
            out.append('段%d 还有%d处空：%s' % (i, len(bl), txt.strip()[:40]))
        if DATE_BLANK.search(txt):
            out.append('段%d 日期没填：%s' % (i, txt.strip()[:40]))
        if re.search('[%s]' % EMPTY_BOX, txt) and not re.search('[☑■√R]', txt):
            out.append('段%d 勾选项一个都没勾：%s' % (i, txt.strip()[:40]))
        if '【待补充' in txt:
            out.append('段%d 有【待补充】：%s' % (i, txt.strip()[:40]))
        if '【待核实' in txt:
            out.append('段%d 有【待核实】（企业核实后删除标记）：%s' % (i, txt.strip()[:40]))
        if INSTR.match(txt.strip()) and len(txt.strip()) > 12 and not re.search(r'[\d]{4}年|公司', txt):
            out.append('段%d 可能是没替换的填写说明：%s' % (i, txt.strip()[:40]))
    for ti, tb in enumerate(pkg.tables(), 1):
        for ri, r in enumerate(tb.findall(q('tr')), 1):
            cells = r.findall(q('tc'))
            for ci, tc in enumerate(cells, 1):
                t = cell_text(tc)
                vm = tc.find(q('tcPr') + '/' + q('vMerge'))
                if vm is not None and (vm.get(q('val')) or 'continue') == 'continue':
                    continue
                if tc.find('.//' + q('tbl')) is not None:
                    continue
                if (not t.strip() or not t.strip('_＿ \u3000')) and ci > 1:
                    prev = cell_text(cells[ci - 2]).strip()
                    if prev and len(prev) <= 16:
                        out.append('表%d-%d-%d 空着（左边是"%s"）' % (ti, ri, ci, prev))
                if re.search('[%s]' % EMPTY_BOX, t) and not re.search('[☑■√R]', t):
                    out.append('表%d-%d-%d 勾选项没勾：%s' % (ti, ri, ci, t[:30]))
                if '【待补充' in t:
                    out.append('表%d-%d-%d 有【待补充】' % (ti, ri, ci))
                if '【待核实' in t:
                    out.append('表%d-%d-%d 有【待核实】' % (ti, ri, ci))
    return out


def cmd_check(a):
    left = check_doc(a.docx)
    say('漏填检查：%s' % ('没有发现明显漏填。' if not left else '共%d处：' % len(left)))
    for x in left:
        say('  · ' + x)
    return 0


def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='按模板填写 Word（保留模板格式）')
    sub = ap.add_subparsers(dest='cmd')
    s1 = sub.add_parser('inspect')
    s1.add_argument('template')
    s1.add_argument('--out')
    s2 = sub.add_parser('fill')
    s2.add_argument('template')
    s2.add_argument('spec')
    s2.add_argument('output')
    s2.add_argument('--replace')
    s3 = sub.add_parser('check')
    s3.add_argument('docx')
    a = ap.parse_args()
    if not a.cmd:
        ap.print_help()
        return 1
    if a.cmd in ('inspect', 'fill') and not a.template.lower().endswith('.docx'):
        say('错误：只支持 .docx 模板。.doc/.wps 请先用 Word 或 WPS 打开，"另存为"docx 格式；PDF 模板请告诉悠米，按模板结构重建。')
        return 2
    return {'inspect': cmd_inspect, 'fill': cmd_fill, 'check': cmd_check}[a.cmd](a)


if __name__ == '__main__':
    sys.exit(main() or 0)
