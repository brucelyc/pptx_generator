#!/usr/bin/env python3
"""build_template_pdf.py plus editable diagram layouts (the other programs are not changed).

  tree       ## 樹狀   indented "- " lines, drawn left to right with connectors
  columns    ## 欄     "### 標題" starts a column, "^ 文字" (or "^2 文字", spanning two)
                       is a box under it; front matter arrow: yes draws arrows between
  rows       ## 列     "- 標籤|內容|內容"
  cards      ## 卡片   "- 標題|說明", front matter cols: N
  longtable  ## 表格   one page, front matter widths: 1,5
  aside      ## 內文 and ## 側欄 ("- " starts a new box)
tree also takes ## 註記 (small text under the drawing). ~~text~~ is struck through.

  python3 build_template_pdf2.py --content 教材.md --out output/教材.pptx
"""
import math
import re

from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

import build_template_pdf as pdf

bt = pdf.bt

ACCENT, LIGHT, WHITE = '1F6FB2', 'DCE9F7', 'FFFFFF'
TOP, BOTTOM, LEFT, WIDTH = 1.22, 5.45, 0.35, 9.3

_paragraph = pdf.paragraph


def paragraph(level, kind, text, size, color=None, bold=False):
    """Like pdf.paragraph, with ~~struck through~~ text."""
    pieces = str(text).split('~~')
    p = _paragraph(level, kind, pieces[0], size, color, bold)
    for n, piece in enumerate(pieces[1:], 1):
        for run in _paragraph(level, kind, piece, size, color, bold).findall(qn('a:r')):
            if n % 2:
                run.find(qn('a:rPr')).set('strike', 'sngStrike')
            p.append(run)
    return p


pdf.paragraph = paragraph


def rgb(value):
    return RGBColor.from_string(value)


def shape_box(slide, x, y, w, h, lines, size, fill=None, line=ACCENT, color=pdf.NAVY,
              center=False, bold=False, middle=True, kind=MSO_SHAPE.RECTANGLE, name='框'):
    shape = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = name
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill)
    else:
        shape.fill.background()
    if line:
        shape.line.color.rgb = rgb(line)
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    shape.shadow.inherit = False
    body = shape._element.find(qn('p:txBody'))
    pr = body.find(qn('a:bodyPr'))
    pr.set('wrap', 'square')
    pr.set('anchor', 'ctr' if middle else 't')
    for side in ('lIns', 'rIns'):
        pr.set(side, str(Inches(0.05)))
    for side in ('tIns', 'bIns'):
        pr.set(side, str(Inches(0.02)))
    for old in body.findall(qn('a:p')):
        body.remove(old)
    for level, mark, text in lines or [(0, 'plain', '')]:
        p = paragraph(level, mark, text, size, color=color, bold=bold)
        if center:
            p.find(qn('a:pPr')).set('algn', 'ctr')
        body.append(p)
    return shape


def need(lines, width, size):
    """Height in inches the paragraphs take at this size."""
    total = 0.0
    for level, kind, text in lines:
        room = max(width - 0.12 - pdf.indent(level, kind)[0], 0.25) * 72
        rows = max(1, math.ceil(bt.units(bt.plain(text.replace('~~', ''))) * size / room))
        total += rows * size * 1.2 + size * 0.25
    return total / 72 + 0.06


def best(page, base, fits, floor=8):
    for size in range(base, floor - 1, -1):
        if fits(size):
            return size
    pdf.crowded(page)
    return floor


def plain_lines(texts):
    return [(0, 'plain', t) for t in texts]


def section(page, name):
    return [s.strip() for s in page['raw'].get(name, [])]


def split_cells(line):
    return bt.fields(re.sub(r'^[-*+]\s+', '', line))


def connector(slide, x1, y1, x2, y2):
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    line.line.color.rgb = rgb(ACCENT)
    line.line.width = Pt(1)


def start(slide, page):
    bt.set_title(slide, page['title'])
    pdf.remove_body(slide)


# ---------------------------------------------------------------- tree

def tight(texts, width, size):
    rows = sum(max(1, math.ceil(bt.units(bt.plain(t.replace('~~', ''))) * size / ((width - 0.12) * 72)))
               for t in texts)
    return rows * size * 1.2 / 72 + 0.045


def draw_tree(slide, page, ctx):
    start(slide, page)
    roots, stack = [], []
    for raw in page['raw'].get('樹狀', []):
        body = raw.lstrip(' ')
        level = (len(raw) - len(body)) // 2
        node = {'text': re.sub(r'^[-*+]\s+', '', body), 'kids': [], 'depth': level}
        del stack[level:]
        (stack[-1]['kids'] if stack else roots).append(node)
        stack.append(node)
    if not roots:
        raise bt.PageError('## 樹狀 is empty')
    nodes = []

    def walk(node):
        nodes.append(node)
        for kid in node['kids']:
            walk(kid)
    for r in roots:
        walk(r)
    depth = max(n['depth'] for n in nodes) + 1
    note = [(0, 'plain', t) for t in section(page, '註記')]
    note_h = need(note, WIDTH, 13) if note else 0
    height = BOTTOM - TOP - note_h
    gap = 0.22
    # column widths follow the longest branch label of each depth
    want = []
    for d in range(depth):
        here = [n for n in nodes if n['depth'] == d]
        inner = [n for n in here if n['kids']] or here
        want.append(min(max(bt.units(bt.plain(n['text'].replace('~~', ''))) for n in inner), 16) + 3)
    want[-1] = max(want[-1], 24)
    scale = (WIDTH - gap * (depth - 1)) / sum(want)
    widths = [w * scale for w in want]
    xs = [LEFT + sum(widths[:d]) + gap * d for d in range(depth)]

    def width_of(n):
        return widths[n['depth']] if n['kids'] else LEFT + WIDTH - xs[n['depth']]

    def measure(n, size):
        own = tight(n['text'].split('／'), width_of(n), size)
        n['own'] = own
        n['span'] = max(own, sum(measure(k, size) + 0.025 for k in n['kids']) - 0.025) if n['kids'] else own
        return n['span']

    size = best(page, 15, lambda s: sum(measure(r, s) + 0.025 for r in roots) <= height)
    total = sum(measure(r, size) for r in roots)
    spare = max(0.0, height - total - 0.025 * len(roots))
    leaves = sum(1 for n in nodes if not n['kids'])
    pad = min(spare / max(leaves, 1), 0.2)

    def place(n, y):
        if not n['kids']:
            h = n['own'] + pad
            n['y'] = y + h / 2
            n['h'] = h
            return h
        used = 0.0
        for k in n['kids']:
            used += place(k, y + used) + 0.025
        used -= 0.025
        n['y'] = (n['kids'][0]['y'] + n['kids'][-1]['y']) / 2
        n['h'] = n['own']
        if n['h'] > used:  # a tall branch label: move its children down to stay centred
            shift(n['kids'], (n['h'] - used) / 2)
            n['y'] = y + n['h'] / 2
        return max(used, n['h'])

    def shift(children, by):
        for child in children:
            child['y'] += by
            shift(child['kids'], by)

    used = sum(place(r, 0) for r in roots)
    offset = TOP + max(0.0, (height - used) / 2)

    y = offset
    for r in roots:
        y += place(r, y) + 0.05
    for n in nodes:
        x, w = xs[n['depth']], width_of(n)
        root = n['depth'] == 0
        box = shape_box(slide, x, n['y'] - n['h'] / 2, w, n['h'], plain_lines(n['text'].split('／')), size,
                        fill=ACCENT if root else LIGHT if n['kids'] else WHITE,
                        color=WHITE if root else pdf.NAVY, name='節點')
        for before in box._element.iter(qn('a:spcBef')):
            before.find(qn('a:spcPts')).set('val', '0')
        if n['kids']:
            middle = x + w + gap / 2
            connector(slide, x + w, n['y'], middle, n['y'])
            ys = [k['y'] for k in n['kids']] + [n['y']]
            connector(slide, middle, min(ys), middle, max(ys))
            for k in n['kids']:
                connector(slide, middle, k['y'], xs[k['depth']], k['y'])
    if note:
        shape_box(slide, LEFT, BOTTOM - note_h, WIDTH, note_h, note, 13, line=None, middle=False, name='註記')


# ---------------------------------------------------------------- columns

def draw_columns(slide, page, ctx):
    start(slide, page)
    cols = []
    for raw in page['raw'].get('欄', []):
        text = raw.strip()
        if text.startswith('### '):
            cols.append({'head': text[4:], 'lines': [], 'foot': None, 'span': 1})
        elif not cols:
            raise bt.PageError('## 欄 must start with ### 標題')
        elif text.startswith('^'):
            m = re.match(r'\^(\d?)\s*(.*)', text)
            cols[-1]['foot'], cols[-1]['span'] = m.group(2).split('／'), int(m.group(1) or 1)
        else:
            cols[-1]['lines'].append(raw)
    if not cols:
        raise bt.PageError('## 欄 is empty')
    lead = plain_lines(section(page, '內文'))
    note = plain_lines(section(page, '註記'))
    top, bottom = TOP, BOTTOM
    if lead and page.get('root'):
        shape_box(slide, LEFT + WIDTH / 2 - 1.6, top, 3.2, 0.55, lead, 18, fill=pdf.NAVY, line=None,
                  color=WHITE, center=True, bold=True, name='總標')
        connector(slide, LEFT + WIDTH / 2, top + 0.55, LEFT + WIDTH / 2, top + 0.7)
        top += 0.8
    elif lead:
        h = need(lead, WIDTH, 18)
        shape_box(slide, LEFT, top, WIDTH, h, lead, 18, line=None, name='內文')
        top += h + 0.06
    if note:
        h = need(note, WIDTH, 16)
        shape_box(slide, LEFT, bottom - h, WIDTH, h, note, 16, line=None, center=True, color=bt.RED, name='註記')
        bottom -= h + 0.06
    count = len(cols)
    arrow = str(page.get('arrow', '')).lower() in ('yes', 'true', '1')
    gap = 0.3 if arrow else 0.12
    width = (WIDTH - gap * (count - 1)) / count
    for c in cols:
        c['parsed'] = pdf.parse(c['lines'])
    foot_h = lambda s: max([need(plain_lines(c['foot']), width * c['span'], s)
                            for c in cols if c['foot']] or [0])
    head_h = lambda s: max(need(plain_lines(c['head'].split('／')), width, s) for c in cols) + 0.08

    def fits(s):
        body = max(need(c['parsed'], width, s) for c in cols)
        return head_h(s) + body + foot_h(s) + 0.2 <= bottom - top

    size = best(page, 18, fits)
    hh, fh = head_h(size), foot_h(size)
    body_h = bottom - top - hh - (fh + 0.12 if fh else 0)
    if not any(c['parsed'] for c in cols):  # headings only: tall heading boxes
        hh, body_h = min(max(1.5, hh + 0.25), bottom - top - (fh + 0.12 if fh else 0)), 0
    else:  # no taller than the longest column needs
        body_h = min(body_h, max(need(c['parsed'], width, size) for c in cols) + 0.5)
    for i, c in enumerate(cols):
        x = LEFT + i * (width + gap)
        shape_box(slide, x, top, width, hh, plain_lines(c['head'].split('／')), size,
                  fill=ACCENT, color=WHITE, center=True, bold=True, name='欄標')
        if body_h:
            shape_box(slide, x, top + hh, width, body_h, c['parsed'], size, fill=WHITE, middle=False, name='欄文')
        if c['foot']:
            fw = width * c['span'] + gap * (c['span'] - 1)
            y = (top + hh + body_h + 0.12) if body_h else top + hh + 0.3
            shape_box(slide, x, y, fw, max(fh, 0.6), plain_lines(c['foot']), size, fill='E2F0D9',
                      line='548235', center=True, kind=MSO_SHAPE.ROUNDED_RECTANGLE,
                      name='欄註')
        if arrow and i < count - 1:
            a = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + width + 0.04),
                                       Inches(top + hh / 2 - 0.13), Inches(gap - 0.08), Inches(0.26))
            a.fill.solid()
            a.fill.fore_color.rgb = rgb(ACCENT)
            a.line.fill.background()


# ---------------------------------------------------------------- rows and cards

def draw_rows(slide, page, ctx):
    start(slide, page)
    rows = [split_cells(s) for s in section(page, '列')]
    if not rows or any(len(r) != len(rows[0]) for r in rows):
        raise bt.PageError('## 列 needs "- 標籤|內容" lines with the same number of fields')
    lead = plain_lines(section(page, '內文'))
    note = plain_lines(section(page, '註記'))
    top, bottom = TOP, BOTTOM
    if lead:
        h = need(lead, WIDTH, 18)
        shape_box(slide, LEFT, top, WIDTH, h, lead, 18, line=None, color=bt.RED, bold=True, name='內文')
        top += h + 0.08
    if note:
        h = need(note, WIDTH, 16)
        shape_box(slide, LEFT, bottom - h, WIDTH, h, note, 16, line=None, center=True, color=bt.RED, name='註記')
        bottom -= h + 0.06
    count = len(rows[0])
    widths = [2.0] + [(WIDTH - 2.0 - 0.1) / (count - 1)] * (count - 1) if count > 1 else [WIDTH]

    def heights(s):
        return [max(need(plain_lines(c.split('／')), widths[j], s) for j, c in enumerate(r)) for r in rows]

    size = best(page, 18, lambda s: sum(heights(s)) + 0.1 * (len(rows) - 1) <= bottom - top)
    hs = heights(size)
    extra = max(0.0, bottom - top - sum(hs) - 0.1 * (len(rows) - 1)) / len(rows)
    y = top
    for row, h in zip(rows, hs):
        h += extra
        x = LEFT
        for j, cell in enumerate(row):
            label = j == 0 and count > 1
            shape_box(slide, x, y, widths[j], h, plain_lines(cell.split('／')), size,
                      fill=ACCENT if label else LIGHT, color=WHITE if label else pdf.NAVY,
                      center=label, line=None, name='列')
            x += widths[j] + (0.1 if j == 0 else 0)
        y += h + 0.1


def draw_cards(slide, page, ctx):
    start(slide, page)
    cards = [split_cells(s) for s in section(page, '卡片')]
    if not cards:
        raise bt.PageError('## 卡片 is empty')
    cols = int(page.get('cols') or (2 if len(cards) <= 4 else 3))
    lines = math.ceil(len(cards) / cols)
    lead = plain_lines(section(page, '內文'))
    top = TOP
    if lead:
        h = need(lead, WIDTH, 18)
        shape_box(slide, LEFT, top, WIDTH, h, lead, 18, line=None, name='內文')
        top += h + 0.08
    gap = 0.12
    width = (WIDTH - gap * (cols - 1)) / cols
    height = (BOTTOM - top - gap * (lines - 1)) / lines

    def content(card):
        return [(0, 'plain', t) for c in card for t in c.split('／')]

    size = best(page, 20, lambda s: all(need(content(c), width, s) <= height for c in cards))
    height = min(height, max(need(content(c), width, size) for c in cards) + 0.45)
    top += max(0.0, (BOTTOM - top - lines * height - gap * (lines - 1)) / 2)
    for i, card in enumerate(cards):
        row, col = divmod(i, cols)
        in_row = min(cols, len(cards) - row * cols)
        x = LEFT + col * (width + gap) + (cols - in_row) * (width + gap) / 2  # centre a short last row
        described = len(card) > 1
        shape_box(slide, x, top + row * (height + gap), width, height, content(card), size,
                  fill=LIGHT if described else ACCENT, color=pdf.NAVY if described else WHITE,
                  line=None, center=True, kind=MSO_SHAPE.ROUNDED_RECTANGLE, name='卡片')


# ---------------------------------------------------------------- table and aside

def draw_longtable(slide, page, ctx):
    start(slide, page)
    rows = bt.table_rows(page)
    columns = len(rows[0]) if rows else 0
    if len(rows) < 2 or any(len(r) != columns for r in rows):
        raise bt.PageError('## 表格 needs a header and rows with the same number of columns')
    ratio = [float(v) for v in str(page.get('widths') or ','.join('1' * columns)).split(',')]
    if len(ratio) != columns:
        raise bt.PageError('widths: needs %d numbers' % columns)
    widths = [WIDTH * r / sum(ratio) for r in ratio]

    def heights(s):
        return [max(need(plain_lines(c.split('／')), widths[j], s) for j, c in enumerate(r)) + 0.04 for r in rows]

    size = best(page, 16, lambda s: sum(heights(s)) <= BOTTOM - TOP)
    hs = heights(size)
    table = slide.shapes.add_table(len(rows), columns, Inches(LEFT), Inches(TOP),
                                   Inches(WIDTH), Inches(sum(hs))).table
    for j, w in enumerate(widths):
        table.columns[j].width = Inches(w)
    for i, row in enumerate(rows):
        table.rows[i].height = Inches(hs[i])
        for j, value in enumerate(row):
            cell = table.cell(i, j)
            cell.margin_left = cell.margin_right = Inches(0.06)
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(ACCENT if i == 0 else LIGHT if i % 2 else WHITE)
            body = cell._tc.find(qn('a:txBody'))
            for old in body.findall(qn('a:p')):
                body.remove(old)
            for text in value.split('／'):
                body.append(paragraph(0, 'plain', text, size, color=WHITE if i == 0 else pdf.NAVY, bold=i == 0))


def draw_aside(slide, page, ctx):
    start(slide, page)
    main = pdf.parse(page['raw'].get('內文', []))
    boxes = []
    for text in section(page, '側欄'):
        if text.startswith('- ') or not boxes:
            boxes.append([])
        boxes[-1] += plain_lines(re.sub(r'^-\s+', '', text).split('／'))
    if not main or not boxes:
        raise bt.PageError('aside needs ## 內文 and ## 側欄')
    mw, sx, sw = 6.55, 7.05, 2.6
    size = best(page, 20, lambda s: need(main, mw, s) <= BOTTOM - TOP)
    pdf.textbox(slide, (LEFT, TOP, mw, BOTTOM - TOP), [paragraph(*item, size=size) for item in main], '內文')
    gap = 0.15
    side = best(page, 15, lambda s: sum(need(b, sw - 0.35, s) + 0.3 + gap for b in boxes) <= BOTTOM - TOP)
    y = TOP + 0.3
    y = min(y, BOTTOM - sum(need(b, sw - 0.35, side) + 0.3 + gap for b in boxes))
    for box in boxes:
        h = need(box, sw - 0.35, side) + 0.3
        shape_box(slide, sx, y, sw, h, box, side, fill='FFF2CC', line='C55A11', name='側欄')
        y += h + gap


for _name, _draw in (('tree', draw_tree), ('columns', draw_columns), ('rows', draw_rows), ('cards', draw_cards),
                     ('longtable', draw_longtable), ('aside', draw_aside)):
    bt.PROTOTYPE[_name] = bt.THEMES[0][2]
    bt.THEMED.add(_name)
    bt.DRAW[_name] = _draw

if __name__ == '__main__':
    bt.main()
