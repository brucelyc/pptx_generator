#!/usr/bin/env python3
"""build_template_table.py plus layouts for page-by-page reproduction of existing material.

New layouts (build_template.py and build_template_table.py are not changed):
  dual     two columns: ## 左欄 / ## 右欄
  text     dense multi-level text: ## 內文   (front matter box: yes for a framed sample)
  image    title and one large picture: ## 圖片 with ![](path)
  outline  repeated agenda, front matter current: N highlights one line
Also: cover ## 講師資訊, chapter ## 導語, and <!-- summary: off --> before the first
page (no summary pages are added or moved).

  python3 build_template_pdf.py --content 教材.md --out output/教材.pptx
"""
import math
import re
from pathlib import Path

from pptx.dml.color import RGBColor
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches

import build_template_table as tb

bt = tb.bt

NAVY = '1F3864'
BLUE = '1F4E9A'
MIN_SIZE = 8
SUMMARY_LINE = re.compile(r'<!--[ \t]*summary[ \t]*[:：][ \t]*off[ \t]*-->', re.I)
IMAGE_LINE = re.compile(r'!\[[^\]]*\]\(<?([^)>]+)>?\)')
LABEL = re.compile(r'^(◆|\(?[0-9a-zA-Z]{1,2}[.)）]|[（(][一二三四五六七八九十]+[)）]|[一二三四五六七八九十]+[、.])\s*')

_read_page = bt.read_page
_build = bt.build
_draw_cover = bt.DRAW['cover']
_draw_chapter = bt.DRAW['chapter']
BASE = [Path('.')]  # folder of the Markdown file; pictures are relative to it


def read_page(name, raw):
    """Like the original, but also keeps the indentation of every section line."""
    page = _read_page(name, raw)
    sections, current = {}, None
    for line in raw.split('\n'):
        if line.strip().startswith('## '):
            current = sections.setdefault(line.strip()[3:].strip(), [])
        elif current is not None and line.strip():
            current.append(line.expandtabs(4).rstrip())
    page['raw'] = sections
    return page


# ---------------------------------------------------------------- paragraphs

def parse(lines):
    """(level, kind, text) for every line: kind is head, bullet, label or plain."""
    out = []
    for line in lines:
        body = line.lstrip(' ')
        level = min((len(line) - len(body)) // 2, 3)
        if body.startswith('### '):
            out.append((0, 'head', body[4:].strip()))
        elif re.match(r'[-*+•]\s+', body):
            out.append((level, 'bullet', re.sub(r'^[-*+•]\s+', '', body)))
        elif LABEL.match(body):
            out.append((level, 'label', body))
        else:
            out.append((level, 'plain', body))
    return out


def indent(level, kind):
    """(left margin, hanging indent) in inches."""
    hang = 0.18 if kind == 'bullet' else 0.3 if kind == 'label' else 0.0
    return level * 0.22 + hang, hang


def fit_lines(items_, width, height, base):
    """Largest size at which the paragraphs fit; (size, fits)."""
    size = base
    while True:
        used = 0.0
        for level, kind, text in items_:
            room = max(width - 0.15 - indent(level, kind)[0], 0.5) * 72
            used += max(1, math.ceil(bt.units(bt.plain(text)) * size / room)) * size * 1.2 + size * 0.25
        fits = used <= (height - 0.1) * 72
        if fits or size <= MIN_SIZE:
            return size, fits
        size -= 1


def paragraph(level, kind, text, size, color=None, bold=False):
    left, hang = indent(level, kind)
    color = color or (BLUE if kind == 'head' else NAVY)
    bullet = ('<a:buFont typeface="Arial"/><a:buChar char="%s"/>' % ('•' if level == 0 else '–')
              if kind == 'bullet' else '<a:buNone/>')
    ppr = parse_xml('<a:pPr %s marL="%d" indent="%d"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc>'
                    '<a:spcBef><a:spcPts val="%d"/></a:spcBef>%s</a:pPr>'
                    % (bt.NSDECL, Inches(left), -Inches(hang), int(size * 25), bullet))
    rpr = parse_xml('<a:rPr %s sz="%d"%s><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:rPr>'
                    % (bt.NSDECL, size * 100, ' b="1"' if bold or kind == 'head' else '', color))
    return bt.make_para((ppr, rpr), text)


def textbox(slide, box, paragraphs, name, frame=False):
    shape = slide.shapes.add_textbox(*(Inches(v) for v in box))
    shape.name = name
    if frame:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(0xFF, 0xF2, 0xCC)
        shape.line.color.rgb = RGBColor(0xBF, 0x8F, 0x00)
    body = shape._element.find(qn('p:txBody'))
    pr = body.find(qn('a:bodyPr'))
    pr.set('wrap', 'square')
    for tag in ('a:noAutofit', 'a:spAutoFit', 'a:normAutofit'):
        for old in pr.findall(qn(tag)):
            pr.remove(old)
    for old in body.findall(qn('a:p')):
        body.remove(old)
    for p in paragraphs:
        body.append(p)
    return shape


def remove_body(slide):
    shape = bt.body_shape(slide)
    shape._element.getparent().remove(shape._element)


def crowded(page):
    print('注意：%s「%s」文字過多，已縮到 %d 級仍可能超出，建議拆頁' % (page['filename'], page['title'], MIN_SIZE))


# ---------------------------------------------------------------- layouts

def draw_dual(slide, page, ctx):
    bt.set_title(slide, page['title'])
    remove_body(slide)
    columns = []
    for section, head_key in (('左欄', 'left_title'), ('右欄', 'right_title')):
        lines = parse(page['raw'].get(section, []))
        if page.get(head_key):
            lines.insert(0, (0, 'head', str(page[head_key])))
        if not lines:
            raise bt.PageError('## %s is empty' % section)
        columns.append(lines)
    fitted = [fit_lines(c, 4.45, 4.2, 18) for c in columns]
    size = min(s for s, _ in fitted)  # both columns use the same size
    if not all(ok for _, ok in fitted):
        crowded(page)
    for x, name, lines in zip((0.4, 5.15), ('左欄', '右欄'), columns):
        textbox(slide, (x, 1.22, 4.45, 4.2), [paragraph(*item, size=size) for item in lines], name)


def draw_text(slide, page, ctx):
    bt.set_title(slide, page['title'])
    remove_body(slide)
    lines = parse(page['raw'].get('內文', []))
    if not lines:
        raise bt.PageError('## 內文 is empty')
    size, ok = fit_lines(lines, 9.1, 4.2, 22)
    if not ok:
        crowded(page)
    textbox(slide, (0.45, 1.22, 9.1, 4.2), [paragraph(*item, size=size) for item in lines], '內文',
            frame=str(page.get('box', '')).lower() in ('yes', 'true', '1'))


def picture_path(page):
    for line in page['raw'].get('圖片', []):
        found = IMAGE_LINE.search(line)
        if found:
            path = BASE[0] / found.group(1).strip()
            if not path.is_file():
                raise bt.PageError('picture not found: %s' % found.group(1))
            if path.suffix.lower() not in ('.png', '.jpg', '.jpeg', '.gif', '.bmp'):
                raise bt.PageError('picture must be png or jpg: %s' % path.name)
            return path
    return None


def place_picture(slide, path, box):
    """Fit inside box (inches) without distorting, centred."""
    x, y, w, h = (Inches(v) for v in box)
    pic = slide.shapes.add_picture(str(path), x, y)
    scale = min(w / pic.width, h / pic.height)
    pic.width, pic.height = int(pic.width * scale), int(pic.height * scale)
    pic.left, pic.top = int(x + (w - pic.width) / 2), int(y + (h - pic.height) / 2)


def draw_image(slide, page, ctx):
    bt.set_title(slide, page['title'])
    remove_body(slide)
    path = picture_path(page)
    if path is None:
        raise bt.PageError('## 圖片 needs a line like ![](pictures/p03.jpg)')
    caption = page.get('subtitle')
    place_picture(slide, path, (0.4, 1.22, 9.2, 3.88 if caption else 4.3))
    if caption:
        textbox(slide, (0.45, 5.12, 9.1, 0.4), [paragraph(0, 'plain', caption, 14)], '圖說')


def draw_outline(slide, page, ctx):
    bt.set_title(slide, page['title'])
    remove_body(slide)
    lines = parse(page['raw'].get('重點內容', []))
    if not lines:
        raise bt.PageError('## 重點內容 is empty')
    path = picture_path(page)
    width = 5.4 if path else 9.0
    size, ok = fit_lines(lines, width, 4.0, 24)
    if not ok:
        crowded(page)
    current = int(page.get('current') or 0)
    paragraphs, number = [], 0
    for level, kind, text in lines:
        number += level == 0
        on = level == 0 and number == current
        paragraphs.append(paragraph(level, kind, text, size, color=bt.RED if on else None, bold=on))
    textbox(slide, (0.6, 1.3, width, 4.0), paragraphs, '大綱')
    if path:
        place_picture(slide, path, (6.2, 1.4, 3.4, 3.8))


def draw_cover(slide, page, ctx):
    _draw_cover(slide, page, ctx)
    info = bt.items(page, '講師資訊')
    if info:
        shape = bt.body_shape(slide)
        lines = [page['subtitle']] if page['subtitle'] else []
        lines += [str(page['author'])] if page.get('author') else []
        x, y, w = shape.left, shape.top, shape.width
        shape.left, shape.top, shape.width, shape.height = x, y - Inches(0.3), w, Inches(2.1)
        bt.set_text(shape, lines + info, 15, floor=9)


def draw_chapter(slide, page, ctx):
    _draw_chapter(slide, page, ctx)
    text = str(page.get('title_lines') or page['title']).split('|')
    if re.match(r'^(第.{1,4}(部分|章|篇|單元)|附錄)', text[0]):  # already numbered
        bt.set_text(bt.title_shape(slide), text, 26 if bt.items(page, '導語') else 32, floor=20)
    intro = bt.items(page, '導語')
    if intro:
        shape = bt.body_shape(slide)
        x, y, w = shape.left, shape.top, shape.width
        shape.left, shape.top, shape.width, shape.height = x, y, w, Inches(2.3)
        bt.set_text(shape, intro, 18, floor=10)


# ---------------------------------------------------------------- build

def build(content, template, out, panel=None, theme=None):
    BASE[0] = content.parent if content.is_file() else content
    head = ''
    if content.is_file():
        head = bt.SEPARATOR.split(bt.read_text(content).strip())[0]
    previous = bt.close_chapters
    if SUMMARY_LINE.search(head):
        bt.close_chapters = tb.split_tables
    try:
        return _build(content, template, out, panel, theme)
    finally:
        bt.close_chapters = previous


for _name, _draw in (('dual', draw_dual), ('text', draw_text), ('image', draw_image), ('outline', draw_outline)):
    bt.PROTOTYPE[_name] = bt.THEMES[0][2]  # plain content slide
    bt.THEMED.add(_name)
    bt.DRAW[_name] = _draw
bt.DRAW['cover'] = draw_cover
bt.DRAW['chapter'] = draw_chapter
bt.read_page = read_page
bt.build = build

if __name__ == '__main__':
    bt.main()
