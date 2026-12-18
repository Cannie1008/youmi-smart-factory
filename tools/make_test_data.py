#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成智能工厂虚构测试资料（需要 Pillow、reportlab）：python make_test_data.py 输出文件夹"""
import io, os, sys
from PIL import Image, ImageDraw, ImageFont
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader

out = sys.argv[1] if len(sys.argv) > 1 else '测试资料'
for d in ('截图', '现场照片'):
    os.makedirs(os.path.join(out, d), exist_ok=True)
FONT = next((f for f in ('/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc', 'C:/Windows/Fonts/msyh.ttc', 'C:/Windows/Fonts/simhei.ttf') if os.path.exists(f)), None)
f = lambda s: ImageFont.truetype(FONT, s) if FONT else ImageFont.load_default()


def doc(title, lines, border=None, seal=False, w=2480, h=3508, m=380):
    im = Image.new('RGB', (w, h), (253, 252, 248)); d = ImageDraw.Draw(im)
    if border:
        d.rectangle([m, m, w - m, h - m], outline=border, width=18)
    d.text((w // 2 - len(title) * 48, m + 260), title, font=f(96), fill=(150, 20, 20) if border else (20, 20, 20))
    for i, l in enumerate(lines):
        d.text((m + 200, m + 600 + i * 170), l, font=f(62), fill=(30, 30, 30))
    if seal:
        d.ellipse([w - m - 700, h - m - 900, w - m - 250, h - m - 450], outline=(210, 0, 0), width=16)
        d.text((w - m - 590, h - m - 720), '公 章', font=f(80), fill=(210, 0, 0))
    return im


c = canvas.Canvas(os.path.join(out, '资质证明汇编（扫描件）.pdf'), pagesize=A4)
for im in [doc('营 业 执 照', ['名称：某某智能装备有限公司（示例）', '统一社会信用代码：9100000000000000XX'], border=(150, 20, 20), seal=True),
           doc('智能制造能力成熟度自评估报告', ['评估依据：GB/T 39116-2020', '评估结果：三级（示例）', '评估范围：总装工厂（示例）']),
           doc('关于公布先进级智能工厂名单的通知', ['……', '序号12  某某智能装备有限公司  总装智能工厂（示例）'], seal=True)]:
    b = io.BytesIO(); im.save(b, 'JPEG', quality=85); b.seek(0)
    c.drawImage(ImageReader(b), 0, 0, *A4); c.showPage()
c.save()


def shot(name, title, rows, color=(34, 88, 160)):
    im = Image.new('RGB', (1920, 1080), (242, 245, 250)); d = ImageDraw.Draw(im)
    d.rectangle([0, 0, 1920, 70], fill=color); d.text((30, 12), title, font=f(36), fill=(255, 255, 255))
    d.text((1450, 18), '2026-11-20 10:32:15', font=f(30), fill=(255, 255, 255))
    for i, r in enumerate(rows):
        d.text((60, 120 + i * 70), r, font=f(32), fill=(30, 30, 30))
    im.save(os.path.join(out, '截图', name))


shot('S09-APS排产界面.png', 'APS高级计划与排程（示例）', ['订单数：128  已排：126', '客户名称：已打码'])
shot('S24-视觉检测结果.png', '视觉缺陷检测系统（示例）', ['今日检测：12,036件  识别缺陷：37件', '模型：外观缺陷识别模型（示例）'], (20, 120, 90))
shot('S16-能源管理系统.png', '能源管理系统（示例）', ['实时负荷：1,286 kW', '分项计量点：146个'], (120, 80, 20))
Image.new('RGB', (4000, 3000), (120, 130, 140)).save(os.path.join(out, '现场照片', '视觉检测工位.jpg'), quality=88)
print('测试资料已生成：%s' % out)
