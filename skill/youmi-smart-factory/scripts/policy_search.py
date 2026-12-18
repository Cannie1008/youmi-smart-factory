#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
悠米一下·最新政策检索（智能工厂，联网，只用标准库）  v1.1
WorkBuddy 自带联网搜索时，优先用自带的；没有时用本脚本。检索结果只是线索，必须打开原文核对发文机关、日期和文号。

  python policy_search.py latest --level 省级 --province 某省 [--city 某市] [--year 2027] --ws 悠米工作区
      按标准检索式查国家、省、市最新的智能工厂梯度培育通知、要素条件和场景指引，汇总到 悠米工作区/通知/最新政策检索.md
  python policy_search.py search "关键词" [--n 10]
      单次搜索，政府网站排前面
  python policy_search.py fetch 网址 --ws 悠米工作区 [--download]
      读取通知网页正文（存到 悠米工作区/通知/），列出附件；加 --download 把附件（模板等）下载到 通知/附件/
"""
import argparse
import hashlib
import html
import json
import os
import re
import sys
import time
import urllib.parse
import urllib.request

UA = ('Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) '
      'Chrome/124.0 Safari/537.36')
ATT_EXT = ('.pdf', '.doc', '.docx', '.xls', '.xlsx', '.wps', '.et', '.zip', '.rar', '.ofd', '.7z')
DATE = re.compile(r'(20\d{2})\s*[-年/.]\s*(\d{1,2})\s*[-月/.]\s*(\d{1,2})')


def say(*a):
    try:
        print(*a)
        sys.stdout.flush()
    except (BrokenPipeError, OSError):
        pass


def get(url, timeout=15, binary=False):
    req = urllib.request.Request(url, headers={'User-Agent': UA, 'Accept-Language': 'zh-CN,zh;q=0.9'})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        data = r.read()
        if binary:
            return data, r.headers.get('Content-Type', '')
        cs = r.headers.get_content_charset()
    if not cs:
        m = re.search(rb'charset=["\']?([A-Za-z0-9_-]+)', data[:3000])
        cs = m.group(1).decode('ascii', 'ignore') if m else 'utf-8'
    for enc in (cs, 'utf-8', 'gb18030'):
        try:
            return data.decode(enc)
        except Exception:
            continue
    return data.decode('utf-8', 'replace')


def strip_tags(s):
    s = re.sub(r'(?is)<(script|style|noscript)[^>]*>.*?</\1>', ' ', s)
    s = re.sub(r'(?i)<br\s*/?>|</p>|</div>|</li>|</tr>|</h\d>', '\n', s)
    s = re.sub(r'<[^>]+>', ' ', s)
    s = html.unescape(s)
    s = re.sub(r'[ \t\u3000\xa0]+', ' ', s)
    return re.sub(r'\n\s*\n+', '\n', s).strip()


def find_date(*texts):
    for t in texts:
        m = DATE.search(t or '')
        if m:
            y, mo, d = m.groups()
            if 1 <= int(mo) <= 12 and 1 <= int(d) <= 31:
                return '%s-%02d-%02d' % (y, int(mo), int(d))
    m = re.search(r'/(20\d{2})(\d{2})/?(?:t(20\d{2})(\d{2})(\d{2}))?', ' '.join(t or '' for t in texts))
    if m and m.group(3):
        return '%s-%s-%s' % (m.group(3), m.group(4), m.group(5))
    if m:
        return '%s-%s' % (m.group(1), m.group(2))
    return ''


def is_gov(url):
    host = urllib.parse.urlparse(url).netloc.lower()
    return host.endswith('.gov.cn') or host.endswith('gov.cn') or '.gov.cn:' in host


def parse_bing(h):
    out = []
    for m in re.finditer(r'(?is)<li class="b_algo".*?</li>', h):
        block = m.group(0)
        a = re.search(r'(?is)<h2[^>]*>\s*<a[^>]+href="([^"]+)"[^>]*>(.*?)</a>', block)
        if not a:
            continue
        url, title = html.unescape(a.group(1)), strip_tags(a.group(2))
        sn = re.search(r'(?is)<p[^>]*>(.*?)</p>', block)
        out.append({'title': title, 'url': url, 'snippet': strip_tags(sn.group(1)) if sn else ''})
    return out


def parse_so(h):
    out = []
    for m in re.finditer(r'(?is)<h3 class="res-title[^"]*"[^>]*>\s*<a([^>]+)>(.*?)</a>', h):
        attrs = m.group(1)
        u = re.search(r'data-mdurl="([^"]+)"', attrs) or re.search(r'href="([^"]+)"', attrs)
        if not u:
            continue
        out.append({'title': strip_tags(m.group(2)), 'url': html.unescape(u.group(1)), 'snippet': ''})
    return out


def search(q, n=10):
    results, errors = [], []
    for name, url, parser in (('必应', 'https://cn.bing.com/search?q=%s&ensearch=0' % urllib.parse.quote(q), parse_bing),
                              ('360', 'https://www.so.com/s?q=%s' % urllib.parse.quote(q), parse_so)):
        try:
            res = parser(get(url))
            if res:
                for r in res:
                    r['engine'] = name
                results = res
                break
        except Exception as ex:
            errors.append('%s：%s' % (name, ex))
    for r in results:
        r['gov'] = is_gov(r['url'])
        r['date'] = find_date(r['title'], r['snippet'], r['url'])
    results.sort(key=lambda r: (not r['gov'], r['date'] == '', [-int(x) for x in re.findall(r'\d+', r['date'])] or [0]))
    return results[:n], errors


def cmd_search(a):
    res, errs = search(a.query, a.n)
    if not res:
        say('没有检索到结果。%s' % ('；'.join(errs) if errs else ''))
        say('可能原因：这台电脑不能联网或搜索网站限制了访问。请改用WorkBuddy自带的联网搜索，或请用户直接提供通知链接/文件。')
        return 1
    for i, r in enumerate(res, 1):
        say('%d. %s%s %s\n   %s' % (i, '【政府网站】' if r['gov'] else '', r['title'], ('（%s）' % r['date']) if r['date'] else '', r['url']))
    return 0


TOPIC = '智能工厂'


def queries(a, y):
    if TOPIC == '智能工厂':
        qs = ['%d年度智能工厂梯度培育行动 通知 工业和信息化部' % y, '智能工厂梯度培育要素条件 %d年版' % y,
              '智能制造典型场景参考指引 最新版']
        if a.province:
            qs += ['%s %d 智能工厂梯度培育 通知' % (a.province, y), '%s 先进级智能工厂 申报 %d' % (a.province, y),
                   '%s 卓越级 领航级 智能工厂 推荐 %d' % (a.province, y)]
        if a.city:
            qs += ['%s 智能工厂 梯度培育 %d' % (a.city, y), '%s 基础级智能工厂 复核 %d' % (a.city, y)]
        return qs
    qs = ['%d年度 绿色工厂 推荐 动态管理 通知 工业和信息化部' % y]
    if a.province:
        qs += ['%s 工业和信息化厅 %d 绿色工厂 申报 通知' % (a.province, y)]
    if a.city:
        qs += ['%s 工业和信息化局 %d 绿色工厂 申报 通知' % (a.city, y)]
    return qs


def cmd_latest(a):
    y = a.year or time.localtime().tm_year
    qs = queries(a, y)
    seen, rows, errs = set(), [], []
    for q in qs:
        res, e = search(q, 8)
        errs += e
        for r in res:
            if r['url'] in seen:
                continue
            seen.add(r['url'])
            r['query'] = q
            rows.append(r)
    rows.sort(key=lambda r: (not r['gov'], r['date'] == '', [-int(x) for x in re.findall(r'\d+', r['date'])] or [0]))
    if not rows:
        say('没有检索到结果：%s' % ('；'.join(sorted(set(errs))) or '无返回'))
        say('请改用WorkBuddy自带的联网搜索，或请用户提供当年当地通知的链接或文件；台账里注明"政策未联网核实"。')
        return 1
    ws = a.ws or '.'
    L = ['# 最新政策检索（%s，仅为线索，须打开原文核对）' % time.strftime('%Y-%m-%d %H:%M'), '',
         '级别：%s｜地区：%s %s｜年度：%d' % (a.level or '未定', a.province or '', a.city or '', y), '',
         '| 序号 | 标题 | 日期 | 政府网站 | 链接 | 检索式 |', '|---|---|---|---|---|---|']
    for i, r in enumerate(rows[:40], 1):
        L.append('| %d | %s | %s | %s | %s | %s |' % (i, r['title'].replace('|', '｜'), r['date'], '是' if r['gov'] else '否', r['url'], r['query']))
    L += ['', '下一步：①挑出发文机关为工信部门、日期最新、与级别和地区对应的通知；②用 fetch 读原文、下载附件模板；'
          '③与技能内置知识（K01、K04、K12）比对，有变化的以最新通知为准，并在 通知解读.md 记录。']
    path = os.path.join(ws, '通知', '最新政策检索.md')
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(L) + '\n')
    say('检索完成：%d条结果（政府网站%d条），已写入 %s' % (len(rows), sum(1 for r in rows if r['gov']), path))
    for r in rows[:12]:
        say('  %s%s %s %s' % ('【政府】' if r['gov'] else '', r['title'][:40], r['date'], r['url']))
    return 0


def cmd_fetch(a):
    try:
        h = get(a.url, timeout=20)
    except Exception as ex:
        say('读取失败：%s（请在浏览器打开该链接，把正文或附件存到资料文件夹）' % ex)
        return 1
    title = strip_tags((re.search(r'(?is)<title[^>]*>(.*?)</title>', h) or re.search(r'(?is)<h1[^>]*>(.*?)</h1>', h) or [None, ''])[1])
    text = strip_tags(h)
    atts = []
    for m in re.finditer(r'(?is)<a[^>]+href="([^"]+)"[^>]*>(.*?)</a>', h):
        href, label = html.unescape(m.group(1)), strip_tags(m.group(2))
        low = href.lower().split('?')[0]
        if low.endswith(ATT_EXT) or 'download' in low or 'downfile' in low:
            u = urllib.parse.urljoin(a.url, href)
            if u not in [x[0] for x in atts]:
                atts.append((u, label or os.path.basename(low)))
    ws = a.ws or '.'
    tag = hashlib.md5(a.url.encode('utf-8')).hexdigest()[:8]
    outd = os.path.join(ws, '通知')
    os.makedirs(outd, exist_ok=True)
    tp = os.path.join(outd, '通知正文_%s.txt' % tag)
    with open(tp, 'w', encoding='utf-8') as f:
        f.write('标题：%s\n网址：%s\n读取时间：%s\n\n%s\n\n附件：\n%s\n' % (title, a.url, time.strftime('%Y-%m-%d %H:%M'), text[:60000],
                                                              '\n'.join('%s  %s' % (l, u) for u, l in atts)))
    say('标题：%s\n日期线索：%s\n正文已存：%s（%d字）' % (title, find_date(text[:3000]), tp, len(text)))
    for u, l in atts:
        say('  附件：%s  %s' % (l, u))
    if a.download and atts:
        ad = os.path.join(outd, '附件')
        os.makedirs(ad, exist_ok=True)
        for u, l in atts:
            ext = os.path.splitext(urllib.parse.urlparse(u).path)[1].lower()
            name = re.sub(r'[\\/:*?"<>|]', '_', l)[:60]
            if not name.lower().endswith(ATT_EXT):
                name += ext if ext in ATT_EXT else ''
            p = os.path.join(ad, name or ('附件_%s%s' % (tag, ext)))
            if os.path.exists(p):
                say('  已存在，跳过：%s' % p)
                continue
            try:
                data, ctype = get(u, timeout=40, binary=True)
                if len(data) > 50 * 1048576:
                    say('  太大未下载（>50MB）：%s' % u)
                    continue
                with open(p, 'wb') as f:
                    f.write(data)
                say('  已下载：%s（%.1f MB）' % (p, len(data) / 1048576.0))
            except Exception as ex:
                say('  下载失败：%s（%s），请在浏览器手动下载' % (u, ex))
    return 0


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='最新政策检索')
    sub = ap.add_subparsers(dest='cmd')
    s1 = sub.add_parser('search')
    s1.add_argument('query')
    s1.add_argument('--n', type=int, default=10)
    s2 = sub.add_parser('latest')
    s2.add_argument('--level', default='')
    s2.add_argument('--province', default='')
    s2.add_argument('--city', default='')
    s2.add_argument('--industry', default='')
    s2.add_argument('--year', type=int)
    s2.add_argument('--ws')
    s3 = sub.add_parser('fetch')
    s3.add_argument('url')
    s3.add_argument('--ws')
    s3.add_argument('--download', action='store_true')
    a = ap.parse_args(argv)
    if not a.cmd:
        ap.print_help()
        return 1
    return {'search': cmd_search, 'latest': cmd_latest, 'fetch': cmd_fetch}[a.cmd](a)


if __name__ == '__main__':
    sys.exit(main() or 0)
