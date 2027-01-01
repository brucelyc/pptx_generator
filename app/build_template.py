#!/usr/bin/env python3
"""Markdown -> PPTX using template/樣板_合成底圖.pptx. Needs python-pptx, PyYAML, XlsxWriter.

  python3 build_template.py --content FILE.md|DIR --out FILE.pptx [--template FILE]
"""
import argparse
import copy
import math
import re
import sys
import unicodedata
from pathlib import Path

import yaml
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

import themes

ROOT = Path(__file__).resolve().parent
NSDECL = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
          'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
VERSION = '1.2'
EMU = 914400
RED = 'FF0000'

# Chapter colour themes, used in this order and repeated: (chapter slide, content slide)
THEMES = [('藍', 3, 4), ('橘', 5, 6), ('綠', 7, 8), ('紫', 9, 10)]

PROTOTYPE = {
    'cover': 1, 'agenda': 2, 'chapter': None, 'bullets': None, 'summary': 29,
    'qa': 30, 'closing': 31,
    'quiz': 11, 'fill': 12, 'reading': 13,
    'trend': 14, 'items6': 15, 'cycle': 16, 'table': 17, 'growth': 18, 'pyramid': 19,
    'venn': 20, 'breakdown': 21, 'compare': 22, 'timeline': 23, 'map': 24,
    'column': 25, 'bar': 26, 'pie': 27, 'pie2': 28,
}
# layout -> (number of "## 項目" lines, number of | separated fields, last field is a value)
ITEMS = {
    'trend': (4, 3, True), 'items6': (6, 2, False), 'cycle': (4, 2, False),
    'growth': (4, 2, False), 'pyramid': (5, 3, False), 'venn': (3, 2, False),
    'breakdown': (4, 2, False), 'compare': (3, 2, False), 'timeline': (6, 2, False),
    'map': (4, 3, True), 'column': (5, 2, True), 'bar': (5, 2, True),
    'pie': (4, 3, True), 'pie2': (4, 3, True),
}


# pages that take the background of the chapter they belong to
THEMED = set(ITEMS) | {'table', 'quiz', 'fill', 'reading', 'summary'}


# white block: left, top, width, height and soft-edge radius, in inches (slide is 10 x 5.625)
PANEL_BOX = (0.15, 0.2, 9.7, 5.25)
PANEL_SOFT = 0.22
PANEL_OPACITY = 78  # percent; --panel changes it, 0 turns the block off
DEFAULT_THEME = '預設'  # pack applied when the deck names none
NO_THEME = '原樣板'  # keeps the pictures of the template itself
BAKED_NAME = '合成底圖'  # background picture that already contains the block (make_template.py)


def is_baked(layout):
    return any(e.get('name') == BAKED_NAME for e in layout._element.iter(qn('p:cNvPr')))


TEMPLATE_SLIDES = []  # the sample slides of the template being built


class PageError(Exception):
    pass


# ---------------------------------------------------------------- Markdown

# a line of its own that starts a new page in a single-file deck: <!-- slide -->
THEME_LINE = re.compile(r'<!--[ \t]*theme[ \t]*[:：][ \t]*(.*?)[ \t]*-->')
SEPARATOR = re.compile(r'^[ \t]*<!--[ \t]*slide\b.*?-->[ \t]*$', re.M)


def read_text(path):
    return path.read_text(encoding='utf-8-sig').replace('\r\n', '\n')


def split_deck(path):
    """[(page name, page text)] from one Markdown file."""
    text = read_text(path).strip()
    fenced = re.match(r'^(`{3,})[^\n]*\n(.*)\n\1$', text, re.S)  # whole file pasted inside a code fence
    if fenced:
        text = fenced.group(2)
    head, *chunks = SEPARATOR.split(text)
    if not chunks:
        raise SystemExit('%s: no <!-- slide --> separator lines' % path.name)
    if re.sub(r'<!--.*?-->', '', head, flags=re.S).strip():
        raise SystemExit('%s: there is text before the first <!-- slide --> line' % path.name)
    pages, errors = [], []
    for n, chunk in enumerate((c.strip() for c in chunks), 1):
        name = '第%d頁' % n
        if not chunk.startswith('---\n'):
            errors.append('%s: must start with --- (YAML front matter)' % name)
        elif len(re.findall(r'^# ', chunk, re.M)) > 1 or len(re.findall(r'^layout:', chunk, re.M)) > 1:
            errors.append('%s: looks like two pages, a <!-- slide --> line is missing' % name)
        pages.append((name, chunk))
    if errors:
        raise SystemExit('\n'.join(errors))
    return pages


def deck_theme(content, pages):
    """Background pack named in the deck itself, if any."""
    if content.is_file():
        found = THEME_LINE.search(SEPARATOR.split(read_text(content))[0])
        return found.group(1) if found else None
    return pages[0].get('theme')


def read_page(name, raw):
    meta, body = {}, raw
    m = re.match(r'^---\n(.*?)\n---\n(.*)$', raw, re.S)
    if m:
        meta, body = yaml.safe_load(m.group(1)) or {}, m.group(2)
    page = dict(meta, filename=name, title='', subtitle='', sections={})
    section = None
    for line in body.split('\n'):
        s = line.strip()
        if s.startswith('## '):
            section = s[3:].strip()
            page['sections'][section] = []
        elif s.startswith('# '):
            page['title'] = s[2:].strip()
        elif s.startswith('> ') and section is None and not page['subtitle']:
            page['subtitle'] = s[2:].strip()
        elif section and s:
            page['sections'][section].append(s)
    return page


def items(page, name):
    return [re.sub(r'^\d+[.)]\s+', '', re.sub(r'^[-*+]\s+', '', s)).strip()
            for s in page['sections'].get(name, [])]


def fields(line):
    return [c.strip() for c in re.split(r'(?<!\\)[|｜]', line.strip().strip('|'))]


def table_rows(page):
    rows = [fields(s) for s in page['sections'].get('表格', []) if s.startswith('|')]
    return [r for r in rows if not all(re.fullmatch(r':?-{3,}:?', c) for c in r)]


def number(text):
    try:
        return float(str(text).rstrip('%％').replace(',', ''))
    except ValueError:
        raise PageError('not a number: %r' % text)


def records(page):
    count, width, valued = ITEMS[page['layout']]
    lines = items(page, '項目')
    if len(lines) != count:
        raise PageError('## 項目 needs exactly %d lines, got %d' % (count, len(lines)))
    out = [fields(s) for s in lines]
    for r in out:
        if len(r) != width:
            raise PageError('each ## 項目 line needs %d fields separated by |: %r' % (width, ' | '.join(r)))
        if valued:
            number(r[-1])
    if valued and page['layout'] in ('map', 'column', 'bar', 'pie', 'pie2') and str(page.get('unit', '%')) == '%':
        if any(not 0 <= number(r[-1]) <= 100 for r in out):
            raise PageError('percentages must be between 0 and 100')
    if page['layout'] in ('pie', 'pie2'):
        total = sum(number(r[-1]) for r in out)
        if abs(total - 100) > 0.5:
            raise PageError('pie values must add up to 100, got %g' % total)
    return out


# ---------------------------------------------------------------- text

MARKERS = [('==', '==', 'red'), ('**', '**', 'bold'), ('++', '++', 'underline')]


def runs(text):
    out, stack, buf, i = [], [], '', 0
    text = str(text or '')

    def flush():
        nonlocal buf
        if buf:
            out.append((buf, {k for _, _, k in stack}))
        buf = ''

    while i < len(text):
        if text[i] == '\\' and i + 1 < len(text) and text[i + 1] in '=*+|｜\\':
            buf += text[i + 1]
            i += 2
            continue
        if stack and text.startswith(stack[-1][1], i):
            flush()
            i += len(stack.pop()[1])
            continue
        found = next((m for m in MARKERS if text.startswith(m[0], i)
                      and text.find(m[1], i + len(m[0])) > i), None)
        if found:
            flush()
            stack.append(found)
            i += len(found[0])
            continue
        buf += text[i]
        i += 1
    flush()
    return out or [('', set())]


def plain(text):
    return ''.join(t for t, _ in runs(text))


def units(text):
    return sum(1.0 if unicodedata.east_asian_width(c) in 'WF' else 0.56 for c in plain(text))


def fit(texts, width, height, base, floor=10, spacing=1.0):
    """Largest point size <= base at which the paragraphs fit a width x height (EMU) box."""
    w = max(width - 182880, 182880) / 12700.0
    h = max(height - 91440, 182880) / 12700.0
    size = base
    while size > floor:
        if sum(max(1, math.ceil(units(t) * size / w)) for t in texts) * size * 1.2 * spacing <= h:
            break
        size -= 1
    return size


def style_of(body):
    """(pPr, rPr) of the first paragraph of a template text body."""
    para = body.find(qn('a:p'))
    ppr = para.find(qn('a:pPr'))
    rpr = para.find(qn('a:r') + '/' + qn('a:rPr'))
    if rpr is None:
        rpr = para.find(qn('a:endParaRPr'))
    return ppr, rpr


def make_para(style, text, size=None):
    ppr, rpr = style
    p = parse_xml('<a:p %s/>' % NSDECL)
    if ppr is not None:
        p.append(copy.deepcopy(ppr))
    for piece, st in runs(text):
        r = parse_xml('<a:r %s><a:rPr lang="zh-TW" altLang="en-US"/><a:t/></a:r>' % NSDECL)
        new = r.find(qn('a:rPr'))
        if rpr is not None:
            for key, value in rpr.attrib.items():
                if key not in ('err', 'dirty'):
                    new.set(key, value)
            for child in rpr:
                if child.tag not in (qn('a:hlinkClick'), qn('a:hlinkMouseOver')):
                    new.append(copy.deepcopy(child))
        if size:
            new.set('sz', str(int(size * 100)))
        if st & {'bold', 'red'}:
            new.set('b', '1')
        if 'underline' in st:
            new.set('u', 'sng')
        if 'red' in st:
            for tag in ('a:noFill', 'a:solidFill', 'a:gradFill'):
                for old in new.findall(qn(tag)):
                    new.remove(old)
            ln = new.find(qn('a:ln'))
            new.insert(0 if ln is None else list(new).index(ln) + 1,
                       parse_xml('<a:solidFill %s><a:srgbClr val="%s"/></a:solidFill>' % (NSDECL, RED)))
        r.find(qn('a:t')).text = piece
        p.append(r)
    return p


def fill_body(body, texts, size=None, style=None):
    """Replace the paragraphs of a txBody, keeping the template's style."""
    style = style or style_of(body)
    new = [make_para(style, t, size) for t in texts]
    for old in body.findall(qn('a:p')):
        body.remove(old)
    for p in new:
        body.append(p)
    pr = body.find(qn('a:bodyPr'))
    for tag in ('a:noAutofit', 'a:normAutofit', 'a:spAutoFit'):
        for old in pr.findall(qn(tag)):
            pr.remove(old)


def set_text(shape, texts, base, floor=10, spacing=1.0, width=None, height=None):
    texts = [texts] if isinstance(texts, str) else texts
    size = fit(texts, width or shape.width, height or shape.height, base, floor, spacing)
    fill_body(shape._element.find(qn('p:txBody')), texts, size)


# ---------------------------------------------------------------- shapes

def walk(shapes):
    for s in shapes:
        if s.shape_type == 6:
            yield from walk(s.shapes)
        else:
            yield s


def by_text(slide, key):
    """All shapes (document order) whose whole text equals the template sample text."""
    found = [s for s in walk(slide.shapes) if s.has_text_frame and s.text_frame.text.strip() == key]
    if not found:
        raise SystemExit('Template sample text not found: %r' % key)
    return found


def by_id(slide, sid):
    for s in walk(slide.shapes):
        if s.shape_id == sid:
            return s
    raise SystemExit('Template shape id not found: %s' % sid)


def drop(slide, *ids):
    for el in slide._element.iter(qn('p:sp'), qn('p:pic'), qn('p:cxnSp'), qn('p:grpSp'), qn('p:graphicFrame')):
        nv = el[0].find(qn('p:cNvPr'))
        if nv is not None and int(nv.get('id')) in ids:
            el.getparent().remove(el)


def title_shape(slide):
    for s in slide.placeholders:
        ph = s._element.find('.//' + qn('p:ph'))
        if ph.get('type') in ('title', 'ctrTitle'):
            return s
    return by_id(slide, 22)  # the first pie slide has a plain text box as title


def body_shape(slide):
    for s in slide.placeholders:
        if s._element.find('.//' + qn('p:ph')).get('type') not in ('title', 'ctrTitle'):
            return s
    raise SystemExit('Template body placeholder not found')


def set_title(slide, text):
    set_text(title_shape(slide), text, 32, floor=20)


def tables(slide):
    return [s for s in slide.shapes if s.has_table]


def set_cell(cell, text, base, width, height):
    body = cell._tc.find(qn('a:txBody'))
    size = fit([text], width, height, base, floor=9)
    fill_body(body, [text], size)


def heading(slide, page, sample):
    shape = by_text(slide, sample)[0]
    text = page.get('chart_title')
    if text:
        set_text(shape, str(text), 18)
    else:
        shape._element.getparent().remove(shape._element)


def pair(slide, name_key, desc_key, name, desc, name_base=18, desc_base=14, occurrence=0):
    if name_key:
        set_text(by_text(slide, name_key)[occurrence], name, name_base, floor=9)
    set_text(by_text(slide, desc_key)[occurrence], desc, desc_base, floor=9)


def label(value, unit):
    return '%g%s' % (number(value), unit)


# ---------------------------------------------------------------- layouts

def draw_cover(slide, page, ctx):
    set_text(title_shape(slide), str(page.get('title_lines') or page['title']).split('|'), 44, floor=28)
    lines = [page['subtitle']] if page['subtitle'] else []
    if page.get('author'):
        lines.append(str(page['author']))
    set_text(body_shape(slide), lines or [''], 18, floor=12)


def draw_agenda(slide, page, ctx):
    texts = items(page, '重點內容')
    if not 1 <= len(texts) <= 6:
        raise PageError('agenda needs 1-6 lines in ## 重點內容')
    set_title(slide, page['title'])
    set_text(body_shape(slide), texts, 24, floor=14, spacing=1.3)


def draw_chapter(slide, page, ctx):
    text = str(page.get('title_lines') or page['title']).split('|')
    if not re.match(r'^\d+\s*[.、]', text[0]):
        text[0] = '%d.%s' % (ctx['chapter'], text[0])
    set_text(title_shape(slide), text, 32, floor=20)
    set_text(body_shape(slide), page['subtitle'] or '', 18, floor=12)


def bullets(shape, texts, width=None):
    if not 1 <= len(texts) <= 6:
        raise PageError('## 重點內容 needs 1-6 lines')
    if width:
        x, y, h = shape.left, shape.top, shape.height
        shape.left, shape.top, shape.width, shape.height = x, y, width, h
    set_text(shape, texts, 24, floor=12, spacing=1.4, width=width)
    body = shape._element.find(qn('p:txBody'))
    for p in body.findall(qn('a:p')):
        ppr = p.find(qn('a:pPr'))
        if ppr is None:
            ppr = parse_xml('<a:pPr %s/>' % NSDECL)
            p.insert(0, ppr)
        ppr.set('marL', '342900')
        ppr.set('indent', '-342900')
        for child in list(ppr):
            if child.tag.split('}')[1].startswith(('bu', 'spcB', 'spcA')):
                ppr.remove(child)
        for xml in ('<a:spcBef %s><a:spcPts val="1200"/></a:spcBef>',
                    '<a:buFont %s typeface="Arial"/>', '<a:buChar %s char="•"/>'):
            ppr.append(parse_xml(xml % NSDECL))


def draw_bullets(slide, page, ctx):
    set_title(slide, page['title'])
    bullets(body_shape(slide), items(page, '重點內容'))


def draw_summary(slide, page, ctx):
    set_title(slide, page['title'])
    bullets(body_shape(slide), items(page, '重點內容'), width=Inches(5.8))


def draw_art(slide, page, ctx):
    """qa / closing: the template picture already carries the message."""


def draw_quiz(slide, page, ctx):
    set_title(slide, page['title'])
    set_text(by_id(slide, 3), page['subtitle'] or '請回答以下問題', 20, floor=14)
    question = items(page, '問題')
    if not question:
        raise PageError('quiz needs ## 問題')
    set_text(by_id(slide, 4), question, 16, floor=11)
    cell = tables(slide)[0].table.cell(0, 0)
    set_cell(cell, '您的答案是？', 16, Inches(8.4), Inches(0.5))


def draw_fill(slide, page, ctx):
    set_title(slide, page['title'])
    set_text(by_id(slide, 3), page['subtitle'] or '填充題', 16, floor=12)
    questions = [fields(s) for s in items(page, '題目')]
    if not 1 <= len(questions) <= 3 or any(len(q) != 4 for q in questions):
        raise PageError('## 題目 needs 1-3 lines: 句子 | 選項A | 選項B | 選項C')
    for n, (tid, gid) in enumerate(((4, 5), (6, 7), (8, 9))):
        if n >= len(questions):
            drop(slide, tid, gid)
            continue
        set_text(by_id(slide, tid), questions[n][0], 14, floor=10)
        table = by_id(slide, gid).table
        for j, option in enumerate(questions[n][1:]):
            set_cell(table.cell(0, j), option, 14, Inches(2.8), Inches(0.43))


def draw_reading(slide, page, ctx):
    set_title(slide, page['title'])
    set_text(by_id(slide, 3), page['subtitle'] or '閱讀短文後回答問題', 16, floor=12)
    text, questions = items(page, '短文'), items(page, '問題')
    if not text or not 1 <= len(questions) <= 2:
        raise PageError('reading needs ## 短文 and 1-2 lines in ## 問題')
    set_text(by_id(slide, 4), text, 16, floor=10, height=Inches(1.15))
    for n, gid in enumerate((5, 6)):
        if n >= len(questions):
            drop(slide, gid)
            continue
        set_cell(by_id(slide, gid).table.cell(0, 0), questions[n], 14, Inches(8.4), Inches(0.43))


def add_chart(slide, kind, names, values, box, colors, unit, labels=True):
    data = CategoryChartData()
    data.categories = [plain(n) for n in names]
    data.add_series('數值', values)
    chart = slide.shapes.add_chart(kind, *box, data).chart
    chart.has_legend = False
    chart.has_title = False
    chart.font.size = Pt(11)
    plot = chart.plots[0]
    series = plot.series[0]
    pie = kind == XL_CHART_TYPE.PIE
    if pie:
        plot.vary_by_categories = True
        for point, color in zip((series.points[i] for i in range(len(values))), colors):
            point.format.fill.solid()
            if isinstance(color, str):
                point.format.fill.fore_color.rgb = RGBColor.from_string(color)
            else:
                point.format.fill.fore_color.theme_color = color
    else:
        axis = chart.value_axis
        axis.tick_labels.font.size = Pt(10)
        axis.has_major_gridlines = True
        if unit == '%':
            axis.minimum_scale, axis.maximum_scale = 0, 100
        if kind == XL_CHART_TYPE.LINE_MARKERS:
            series.smooth = False
            series.format.line.color.theme_color = MSO_THEME_COLOR.ACCENT_1
            labels = True
        else:
            plot.gap_width = 60
            series.format.fill.solid()
            series.format.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
    if labels and kind == XL_CHART_TYPE.LINE_MARKERS:
        plot.has_data_labels = True
        plot.data_labels.number_format = 'General'
        plot.data_labels.number_format_is_linked = False
        plot.data_labels.position = XL_LABEL_POSITION.ABOVE
    return chart


def plot_area(chart, x, y, w, h):
    """Pin the inner plot area (fractions of the chart frame)."""
    area = chart._chartSpace.find('.//' + qn('c:plotArea'))
    layout = area.find(qn('c:layout'))
    if layout is None:
        layout = area.makeelement(qn('c:layout'), {})
        area.insert(0, layout)
    for child in list(layout):
        layout.remove(child)
    layout.append(parse_xml(
        '<c:manualLayout xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'
        '<c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/>'
        '<c:x val="%.3f"/><c:y val="%.3f"/><c:w val="%.3f"/><c:h val="%.3f"/></c:manualLayout>' % (x, y, w, h)))


def draw_trend(slide, page, ctx):
    set_title(slide, page['title'])
    rows, unit = records(page), str(page.get('unit', '%'))
    for n, (old, num) in enumerate((('75%', '一'), ('50%', '二'), ('80%', '三'), ('95%', '四'))):
        set_text(by_text(slide, old)[0], label(rows[n][2], unit), 14, floor=9)
        pair(slide, '項目' + num, '項目說明' + num, rows[n][0], rows[n][1])
    # static line art, its markers, leader lines and the overlapping picture
    drop(slide, 402, 442, 443, 444, 445, 446, 448, 450, 452, 9)
    add_chart(slide, XL_CHART_TYPE.LINE_MARKERS, [r[0] for r in rows], [number(r[2]) for r in rows],
              (Inches(2.0), Inches(2.5), Inches(7.4), Inches(2.9)), [], unit)


def draw_items6(slide, page, ctx):
    set_title(slide, page['title'])
    rows = records(page)
    heading(slide, page, '項目標題')
    table = tables(slide)[0].table
    for j, (name, desc) in enumerate(rows):
        set_cell(table.cell(1, j), name, 16, Inches(1.5), Inches(0.6))
        set_cell(table.cell(2, j), desc, 14, Inches(1.5), Inches(1.3))


def draw_cycle(slide, page, ctx):
    set_title(slide, page['title'])
    rows, ways = records(page), items(page, '作法')
    if len(ways) != 2:
        raise PageError('cycle needs exactly 2 lines in ## 作法')
    set_text(by_text(slide, '作法一')[0], ways[0], 18, floor=10)
    set_text(by_text(slide, '作法二')[0], ways[1], 18, floor=10)
    # order is clockwise: top-left, top-right, bottom-right, bottom-left
    keys = (('項目一', '項目說明一'), ('項目三', '項目說明三'), ('項目二', '項目說明二'), ('項目四', '項目說明四'))
    clockwise = {(False, False): 0, (False, True): 1, (True, True): 2, (True, False): 3}
    order = sorted(range(4), key=lambda i: clockwise[_position(slide, keys[i][0])])
    targets = [keys[i] for i in order]
    shapes = [(by_text(slide, a)[0], by_text(slide, b)[0]) for a, b in targets]
    for (name_shape, desc_shape), (name, desc) in zip(shapes, rows):
        set_text(name_shape, name, 18, floor=9)
        set_text(desc_shape, desc, 14, floor=9)


def _position(slide, key):
    """(row, column) of a labelled shape, in slide coordinates of its top-level group."""
    for top in slide.shapes:
        if top.shape_type == 6 and any(s.has_text_frame and s.text_frame.text.strip() == key
                                       for s in walk(top.shapes)):
            return (top.top > Inches(3), top.left > Inches(5))
    raise SystemExit('Template group not found: %r' % key)


def draw_table(slide, page, ctx):
    set_title(slide, page['title'])
    rows = table_rows(page)
    if not 2 <= len(rows) <= 4 or any(len(r) != 3 for r in rows):
        raise PageError('## 表格 needs a header plus 1-3 rows, exactly 3 columns')
    heading(slide, page, '圖表標題')
    table = tables(slide)[0].table
    trs = table._tbl.findall(qn('a:tr'))
    for tr in trs[len(rows):]:
        table._tbl.remove(tr)
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            set_cell(table.cell(i, j), value, 16, Inches(1.73), Inches(0.78))


def draw_growth(slide, page, ctx):
    set_title(slide, page['title'])
    rows = records(page)
    heading(slide, page, '圖表標題')
    for (name, desc), num in zip(rows, '一二三四'):
        pair(slide, '項目' + num, '項目說明' + num, name, desc)
    set_text(by_text(slide, '橫軸標題')[0], str(page.get('x_label', '')), 14)
    set_text(by_text(slide, '縱軸標題')[0], str(page.get('y_label', '')), 14)


def draw_pyramid(slide, page, ctx):
    set_title(slide, page['title'])
    rows = records(page)
    heading(slide, page, '圖表標題')
    for (level, name, desc), k, num in zip(rows, (5, 4, 3, 2, 1), '五四三二一'):
        set_text(by_text(slide, '等級 %d' % k)[0], level, 16, floor=9)
        pair(slide, '項目' + num, '項目說明' + num, name, desc, 16, 12)


def draw_venn(slide, page, ctx):
    set_title(slide, page['title'])
    for (name, desc), num in zip(records(page), '一二三'):
        pair(slide, '項目' + num, '項目說明' + num, name, desc)
    set_text(by_text(slide, '交集項目')[0], str(page.get('center', '交集')), 18, floor=10)


def draw_breakdown(slide, page, ctx):
    set_title(slide, page['title'])
    rows, groups = records(page), items(page, '分項')
    if len(groups) != 2:
        raise PageError('breakdown needs exactly 2 lines in ## 分項')
    heading(slide, page, '圖表標題')
    set_text(by_text(slide, '分項一')[0], groups[0], 24, floor=12)
    set_text(by_text(slide, '分項二')[0], groups[1], 24, floor=12)
    for (name, desc), num in zip(rows, '一二三四'):
        pair(slide, '細項' + num, '細項說明' + num, name, desc, 16, 12)


def draw_compare(slide, page, ctx):
    set_title(slide, page['title'])
    for (name, desc), num in zip(records(page), '一二三'):
        pair(slide, '項目' + num, '項目%s說明' % num, name, desc)


def draw_timeline(slide, page, ctx):
    set_title(slide, page['title'])
    rows = records(page)
    heading(slide, page, '時程表說明')
    table = tables(slide)[0].table
    for j, (name, desc) in enumerate(rows):
        set_cell(table.cell(0, j), desc, 14, Inches(1.5), Inches(0.9))
        set_cell(table.cell(1, j), name, 16, Inches(1.5), Inches(0.9))


def draw_map(slide, page, ctx):
    set_title(slide, page['title'])
    rows = records(page)
    heading(slide, page, '地圖標題')
    bars = (2877, 2879, 2887, 2889)
    for (name, desc, value), num, old, sid in zip(rows, '一二三四', ('80%', '65%', '55%', '90%'), bars):
        pair(slide, '項目' + num, '項目%s說明' % num, name, desc, 16, 12)
        bar = by_id(slide, sid)
        set_text(bar, label(value, '%'), 12, width=Inches(1.6))
        bar.text_frame.word_wrap = False  # short bars keep the label on one line
        bar.width = int(Inches(1.63) * max(number(value), 2) / 100)


def draw_column(slide, page, ctx):
    set_title(slide, page['title'])
    rows, unit = records(page), str(page.get('unit', '%'))
    heading(slide, page, '圖表標題')
    for (name, value), num, old in zip(rows, '一二三四五', ('75%', '70%', '85%', '65%', '50%')):
        set_text(by_text(slide, old)[0], label(value, unit), 14, floor=9)
        set_text(by_text(slide, '項目' + num)[0], name, 16, floor=9)
    drop(slide, 2686, 2617, 2622, 2627, 2632, 2636, 2619, 2623, 2628, 2687, 2637)
    chart = add_chart(slide, XL_CHART_TYPE.COLUMN_CLUSTERED, [r[0] for r in rows],
                      [number(r[1]) for r in rows],
                      (Inches(0.5), Inches(3.35), Inches(6.72), Inches(2.0)), [], unit)
    plot_area(chart, 0.094, 0.05, 0.863, 0.75)


def draw_bar(slide, page, ctx):
    set_title(slide, page['title'])
    rows, unit = records(page), str(page.get('unit', '%'))
    heading(slide, page, '圖表標題')
    olds = ('60%', '90%', '65%', '75%', '90%')
    shapes = [by_text(slide, v) for v in olds]
    targets = [shapes[0][0], shapes[1][0], shapes[2][0], shapes[3][0], shapes[4][1]]
    names = [by_text(slide, '項目' + num)[0] for num in '一二三四五']
    for (name, value), v, n in zip(rows, targets, names):
        set_text(v, label(value, unit), 14, floor=9)
        set_text(n, name, 14, floor=9)
    drop(slide, 2928, 2899, 2901, 2905, 2907, 2911, 2913, 2917, 2919, 2923, 2925)
    chart = add_chart(slide, XL_CHART_TYPE.BAR_CLUSTERED, [r[0] for r in rows],
                      [number(r[1]) for r in rows],
                      (Inches(0.5), Inches(1.82), Inches(5.1), Inches(3.14)), [], unit)
    chart.category_axis.reverse_order = True
    chart.category_axis.tick_labels.font.size = Pt(10)
    plot_area(chart, 0.22, 0.013, 0.72, 0.764)


def draw_pie(slide, page, ctx):
    set_text(title_shape(slide), page['title'], 32, floor=20)
    rows = records(page)
    # template order of positions: top-left, top-right, bottom-left, bottom-right
    slots = ((5, 6, 17), (9, 10, 19), (7, 8, 18), (11, 12, 20))
    for (name, desc, value), (n, d, v) in zip(rows, slots):
        set_text(by_id(slide, n), name, 22, floor=10)
        set_text(by_id(slide, d), desc, 16, floor=10)
        set_text(by_id(slide, v), label(value, '%'), 22, floor=10)
    drop(slide, 21)
    add_chart(slide, XL_CHART_TYPE.PIE, [r[0] for r in rows], [number(r[2]) for r in rows],
              (Inches(0.78), Inches(1.8), Inches(3.9), Inches(2.9)),
              ['98B2FF', 'F56B6B', '549691', 'EFCA63'], '%')


def draw_pie2(slide, page, ctx):
    set_title(slide, page['title'])
    rows = records(page)
    slots = (('項目一', '項目一說明', 2228), ('項目二', '項目二說明', 2207),
             ('項目三', '項目三說明', 2221), ('項目四', '項目四說明', 2214))
    for (name, desc, value), (n, d, v) in zip(rows, slots):
        pair(slide, n, d, name, desc, 16, 12)
        set_text(by_id(slide, v), label(value, '%'), 14, floor=9)
    # static pie, its icons and the leader lines that pointed into fixed slices
    drop(slide, 2232, 2225, 2204, 2211, 2218, 2224, 2229, 2203, 2208, 2217, 2222, 2210, 2215)
    add_chart(slide, XL_CHART_TYPE.PIE, [r[0] for r in rows], [number(r[2]) for r in rows],
              (Inches(3.69), Inches(1.68), Inches(2.62), Inches(2.62)),
              [MSO_THEME_COLOR.ACCENT_1, MSO_THEME_COLOR.ACCENT_2,
               MSO_THEME_COLOR.ACCENT_4, MSO_THEME_COLOR.ACCENT_3], '%')


DRAW = {name: globals()['draw_' + name] for name in PROTOTYPE if 'draw_' + name in globals()}
DRAW.update(qa=draw_art, closing=draw_art)


# ---------------------------------------------------------------- build

def clone(prs, proto):
    """Append a copy of a template slide (without its notes)."""
    slide = prs.slides.add_slide(proto.slide_layout)
    root = slide._element
    source = proto._element.find(qn('p:cSld'))
    csld = root.find(qn('p:cSld'))
    tree = csld.find(qn('p:spTree'))  # keep the element python-pptx has cached
    for child in list(tree):
        tree.remove(child)
    for child in source.find(qn('p:spTree')):
        tree.append(copy.deepcopy(child))
    background = source.find(qn('p:bg'))
    if background is not None:
        csld.insert(0, copy.deepcopy(background))
    ids = {}
    for rid, rel in proto.part.rels.items():
        if rel.reltype.endswith(('/slideLayout', '/notesSlide')):
            continue
        if rel.is_external:
            ids[rid] = slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            ids[rid] = slide.part.relate_to(rel._target, rel.reltype)
    for node in root.iter():
        for attr in (qn('r:embed'), qn('r:link'), qn('r:id')):
            if node.get(attr) in ids:
                node.set(attr, ids[node.get(attr)])
    return slide


def add_background(slide, layout):
    """Copy the full-page picture of a chapter layout to the bottom of a slide."""
    source = layout._element.find(qn('p:cSld') + '/' + qn('p:spTree') + '/' + qn('p:pic'))
    if source is None:
        raise SystemExit('Template layout has no background picture: %s' % layout.name)
    pic = copy.deepcopy(source)
    blip = pic.find(qn('p:blipFill') + '/' + qn('a:blip'))
    image = layout.part.rels[blip.get(qn('r:embed'))]._target
    blip.set(qn('r:embed'), slide.part.relate_to(image, RT.IMAGE))
    ids = [int(e.get('id')) for e in slide._element.iter(qn('p:cNvPr'))]
    nv = pic.find(qn('p:nvPicPr') + '/' + qn('p:cNvPr'))
    nv.set('id', str(max(ids) + 1))
    nv.set('name', '章節底圖')
    nv.set('descr', '')
    tree = slide.shapes._spTree
    tree.insert(2, pic)  # right after the group properties = behind everything


def add_panel(slide, opacity):
    """Soft-edged translucent white block between the background and the content."""
    tree = slide.shapes._spTree
    number_ = max(int(e.get('id')) for e in slide._element.iter(qn('p:cNvPr'))) + 1
    x, y, w, h = (Inches(v) for v in PANEL_BOX)
    panel = parse_xml(
        '<p:sp %s><p:nvSpPr><p:cNvPr id="%d" name="白色襯底"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="%d"/></a:srgbClr></a:solidFill>'
        '<a:ln><a:noFill/></a:ln><a:effectLst><a:softEdge rad="%d"/></a:effectLst></p:spPr></p:sp>'
        % (NSDECL, number_, x, y, w, h, opacity * 1000, Inches(PANEL_SOFT)))
    # behind all content, but above a background picture that sits on the slide itself
    behind = [i for i, el in enumerate(tree) if el.tag == qn('p:pic')
              and el[0].find(qn('p:cNvPr')).get('name') == '章節底圖']
    tree.insert(behind[0] + 1 if behind else 2, panel)


def speaker_notes(page):
    parts = []
    for name, head in (('解答', '解答'), ('講師備註', '講師備註'), ('插圖提示詞', '插圖提示詞'), ('資料來源', '資料來源')):
        if items(page, name):
            parts.append('【%s】\n' % head + '\n'.join('• ' + plain(s) for s in items(page, name)))
    return '\n\n'.join(parts)


def auto_summary(chapter_pages):
    """A summary made from the chapter's own page titles (no new content)."""
    titles = [p['title'] for p in chapter_pages[1:]] or [chapter_pages[0]['title']]
    return {'layout': 'summary', 'filename': '(自動)', 'title': '本章小結', 'subtitle': '',
            'sections': {'重點內容': ['- ' + t for t in titles[:4]]}}


def close_chapters(pages):
    """Put each chapter's summary page(s) last, adding one where a chapter has none."""
    out, chapter = [], []

    def flush():
        if chapter:
            summaries = [p for p in chapter if p['layout'] == 'summary']
            body = [p for p in chapter if p['layout'] != 'summary']
            out.extend(body + (summaries or [auto_summary(body)]))
            chapter.clear()

    for page in pages:
        # a part cover followed directly by a chapter cover opens one chapter, not two
        part = page['layout'] == 'chapter' and chapter and all(p['layout'] == 'chapter' for p in chapter)
        if not part and (page['layout'] in ('chapter', 'qa', 'closing') or page.get('after_summary')):
            flush()
        if page['layout'] == 'chapter' or chapter:
            chapter.append(page)
        else:
            out.append(page)
    flush()
    return out


def build(content, template, out, panel=None, theme=None):
    if content.is_file():
        sources = split_deck(content)
    else:
        files = sorted((f for f in content.glob('*.md') if f.stem.isdigit()), key=lambda f: int(f.stem))
        if not files:
            raise SystemExit('No pages: give one .md file, or a folder with 001.md, 002.md ... (%s)' % content)
        sources = [(f.name, read_text(f)) for f in files]
    pages = [read_page(name, raw) for name, raw in sources]
    errors = []
    for page in pages:
        page.setdefault('layout', 'bullets')
        if page['layout'] not in PROTOTYPE:
            errors.append('%s: unknown layout %s' % (page['filename'], page['layout']))
        if not page['title']:
            errors.append('%s: missing # title' % page['filename'])
    if errors:
        raise SystemExit('\n'.join(errors))
    pages = close_chapters(pages)

    theme = theme or deck_theme(content, pages)
    if theme == NO_THEME:
        theme = None
    elif not theme and template.name == '樣板_合成底圖.pptx' and DEFAULT_THEME in themes.available(ROOT):
        theme = DEFAULT_THEME  # nothing chosen: use the default pack
    styles = [1, 2, 3, 4]
    if theme:
        files_, settings, warnings = themes.load(ROOT, str(theme))
        styles = themes.chapter_styles(files_)
        if template.name == '樣板_合成底圖.pptx':  # start from the pictures without the block
            template = template.with_name('樣板.pptx')
        if panel is None:
            panel = int(settings.get('opacity', PANEL_OPACITY))
    prs = Presentation(str(template))
    protos = list(prs.slides)
    TEMPLATE_SLIDES[:] = protos
    needed = max(n for n in PROTOTYPE.values() if n)
    if len(protos) < needed:
        raise SystemExit('Template needs the %d sample slides of 樣板.pptx' % needed)
    if theme:
        for warning in warnings:
            print('注意：%s' % warning)
        print('底圖包：%s' % theme)
        if len(styles) != 4:
            print('章節風格 %d 種（%s），依章節輪流使用' % (len(styles), '、'.join('ch%d' % n for n in styles)))
        themes.apply(prs, files_)
        if panel:
            themes.bake_content(prs, panel, PANEL_BOX, PANEL_SOFT, BAKED_NAME)
    if panel is None:
        panel = PANEL_OPACITY
    colors = dict(enumerate(THEMES, 1))  # style number -> (name, chapter slide, content slide)
    for n in styles:
        if n in colors:
            continue
        numbers = []
        # 5 is laid out like 1, 6 like 2 ...: the chapter title stays on alternating sides
        for kind, base in zip(('title', 'content'), THEMES[(n - 1) % len(THEMES)][1:]):
            slide = clone(prs, protos[base - 1])
            themes.add_style(prs, slide, files_.get('ch%d_%s' % (n, kind)), 'ch%d_%s' % (n, kind),
                             panel if kind == 'content' else 0, PANEL_BOX, PANEL_SOFT, BAKED_NAME)
            protos.append(slide)
            numbers.append(len(protos))
        colors[n] = ('風格%d' % n,) + tuple(numbers)
    chapter, report, previous = 0, [], None
    for page in pages:
        layout = page['layout']
        if layout == 'chapter' and previous != 'chapter':  # consecutive covers share one colour
            chapter += 1
        previous = layout
        color, chapter_slide, content_slide = colors[styles[(max(chapter, 1) - 1) % len(styles)]]
        number_ = {'chapter': chapter_slide, 'bullets': content_slide}.get(layout) or PROTOTYPE[layout]
        slide = clone(prs, protos[number_ - 1])
        try:
            DRAW[layout](slide, page, {'chapter': max(chapter, 1)})
        except PageError as error:
            errors.append('%s (%s): %s' % (page['filename'], layout, error))
            continue
        # chart, exercise and summary pages
        if layout in THEMED:
            if chapter or styles[0] != 1:  # the prototype itself carries style 1
                add_background(slide, protos[content_slide - 1].slide_layout)
        baked = chapter and is_baked(protos[content_slide - 1].slide_layout)
        if panel and not baked and (layout == 'bullets' or layout in THEMED):
            add_panel(slide, panel)
        # drop picture links that are no longer used
        used = {v for node in slide._element.iter() for k, v in node.attrib.items()
                if k.startswith(qn('r:id')[:-2])}
        for rid, rel in list(slide.part.rels.items()):
            if rel.reltype.endswith('/image') and rid not in used:
                slide.part.rels.pop(rid)
        note = speaker_notes(page)
        if note:
            slide.notes_slide.notes_text_frame.text = note
        report.append('%s  %-9s %s' % (page['filename'], layout, color + '色' if layout in ('chapter', 'bullets')
                      or chapter and layout in THEMED else ''))
    if errors:
        raise SystemExit('\n'.join(errors))

    id_list = prs.slides._sldIdLst
    for sld_id in list(id_list)[:len(protos)]:
        rid = sld_id.get(qn('r:id'))
        id_list.remove(sld_id)
        prs.part.drop_rel(rid)
    prs.part.rename_slide_parts([s.get(qn('r:id')) for s in id_list])
    prs.core_properties.title = plain(pages[0]['title'])
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return report


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--content', default=str(ROOT / 'content'))
    ap.add_argument('--template', default=str(ROOT / 'template' / '樣板_合成底圖.pptx'))
    ap.add_argument('--out', default=str(ROOT / 'output' / '簡報.pptx'))
    ap.add_argument('--panel', type=int, default=None, choices=range(0, 101),
                    metavar='0-100', help='white block opacity, with --theme or a template without baked backgrounds (0 = none)')
    ap.add_argument('--theme', help='background pack in backgrounds/ (overrides <!-- theme: --> in the deck); '
                         '預設 when none is named, 原樣板 for the template pictures')
    ap.add_argument('--list-themes', action='store_true', help='list the background packs and exit')
    ap.add_argument('--export-theme', metavar='NAME', help="save the template's pictures as backgrounds/NAME")
    args = ap.parse_args()
    print('簡報產生器 %s 版' % VERSION)
    if args.list_themes:
        print('\n'.join(themes.available(ROOT)) or '（沒有底圖包）')
        return
    if args.export_theme:
        folder = ROOT / 'backgrounds' / args.export_theme
        if folder.exists():
            raise SystemExit('已經存在：%s' % folder)
        themes.export(Presentation(str(ROOT / 'template' / '樣板.pptx')), folder)
        print('OK: %s' % folder)
        return
    out = Path(args.out).resolve()
    if out.suffix.lower() != '.pptx':
        out = out.with_name(out.name + '.pptx')
    report = build(Path(args.content).resolve(), Path(args.template).resolve(), out, args.panel, args.theme)
    sys.path.insert(0, str(ROOT / 'scripts'))
    from validate_pptx import validate
    if validate(out):
        raise SystemExit(1)
    print('\n'.join(report))
    print('OK: %d pages -> %s (please check the layout in PowerPoint)' % (len(report), out))


if __name__ == '__main__':
    import build_template_pptx  # adds the multi-column table and the other extra layouts
    build_template_pptx.bt.main()
