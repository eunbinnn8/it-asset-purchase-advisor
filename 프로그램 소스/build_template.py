# -*- coding: utf-8 -*-
"""개발용: 종합 보고에 쓰는 빈 파워포인트 양식(template.pptx)을 만든다. 실행 파일에는 python-pptx가 들어가지 않는다."""
import os, re, sys
from pptx import Presentation
from pptx.util import Inches as I, Pt
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR as T
from pptx.enum.text import MSO_ANCHOR

p = Presentation(); p.slide_width, p.slide_height = I(13.333), I(7.5)
keep = {'Title Slide', 'Title Only'}
for l in list(p.slide_layouts):
    if l.name not in keep: p.slide_layouts.remove(l)
m = p.slide_master


def place(s, x, y, w, h):
    s.left, s.top, s.width, s.height = I(x), I(y), I(w), I(h)
    s.text_frame.margin_left = s.text_frame.margin_right = 0


def setup(shapes):
    for s in shapes:
        t = s.placeholder_format.type
        n = str(t)
        if 'DATE' in n or 'FOOTER' in n: s._element.getparent().remove(s._element)
        elif 'SLIDE_NUMBER' in n: place(s, 11.83, 6.95, 1, .3)
        elif 'BODY' in n: place(s, .5, 1.5, 12.33, 5.2)
        elif 'CENTER_TITLE' in n: place(s, .8, 2.3, 11.5, 1.4)
        elif 'SUBTITLE' in n: place(s, .8, 3.9, 11.5, 1.2)
        elif 'TITLE' in n: place(s, .5, .4, 12.33, .9)


setup(list(m.placeholders))
for l in p.slide_layouts: setup(list(l.placeholders))
part = next(r.target_part for r in m.part.rels.values() if r.reltype.endswith('/theme'))
x = part.blob.decode('utf-8')
C = dict(dk1='1D2B2B', lt1='FFFFFF', dk2='0F3D3E', lt2='E8F1F0', accent1='1F7A6E', accent2='D9622B', accent3='E9A23B', accent4='6C8C8A', accent5='8FBFB4', accent6='54433A', hlink='1F7A6E', folHlink='54433A')
for k, v in C.items(): x = re.sub(r'<a:%s>.*?</a:%s>' % (k, k), '<a:%s><a:srgbClr val="%s"/></a:%s>' % (k, v, k), x, flags=re.S)
x = re.sub(r'(<a:(?:major|minor)Font>\s*)<a:latin[^>]*/>\s*<a:ea[^>]*/>', r'\1<a:latin typeface="맑은 고딕"/><a:ea typeface="맑은 고딕"/>', x)
x = re.sub(r'<a:font script="Hang"[^>]*/>', '<a:font script="Hang" typeface="맑은 고딕"/>', x)
x = x.replace('name="Office Theme"', 'name="전산장비 보고"')
part._blob = x.encode('utf-8')
# 제목 글자: 왼쪽 정렬, 굵게
ns = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
ts = m._element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}titleStyle')
for pr in ts.iter(ns + 'lvl1pPr'): pr.set('algn', 'l')
for r in ts.iter(ns + 'defRPr'):
    r.set('sz', '2800'); r.set('b', '1')
    for c in r.iter(ns + 'schemeClr'): c.set('val', 'tx2')
L = next(l for l in p.slide_layouts if l.name == 'Title Slide')
L.background.fill.solid(); L.background.fill.fore_color.theme_color = T.TEXT_2
for s in list(L.placeholders):
    n = str(s.placeholder_format.type)
    if 'SLIDE_NUMBER' in n: s._element.getparent().remove(s._element); continue
    body = s._element.txBody; ls = body.find(ns + 'lstStyle')
    for c in list(ls): ls.remove(c)
    from lxml import etree
    big = 'CENTER' in n
    ls.append(etree.fromstring('<a:lvl1pPr xmlns:a="%s" marL="0" indent="0" algn="l"><a:buNone/><a:defRPr sz="%d" b="%d"><a:solidFill><a:schemeClr val="%s"/></a:solidFill></a:defRPr></a:lvl1pPr>' % (ns[1:-1], 4000 if big else 1800, big, 'bg1' if big else 'accent5')))
p.save(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'template.pptx'))
