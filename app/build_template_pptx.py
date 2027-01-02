#!/usr/bin/env python3
"""build_template_pdf2.py for decks converted from PowerPoint (pptx_to_md.py).

  dual     column widths follow the amount of text, so the type can be larger
  text     ## 插圖 keeps small pictures at their place; the text avoids them
  native   front matter source: x.pptx, page: N copies the drawn shapes of that
           slide (flow charts stay editable)

  python3 build_template_pptx.py --content 教材.md --out output/教材.pptx
"""
import copy
import re

from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches

import build_template_pdf2 as pdf2

pdf, bt = pdf2.pdf, pdf2.bt

EMU = 914400
PICTURE = re.compile(r'!\[([\d.,]+)\]\(([^)]+)\)')
AREA_TOP, AREA_BOTTOM = 1.22, 5.45
_draw_text = bt.DRAW['text']


def draw_dual(slide, page, ctx):
    bt.set_title(slide, page['title'])
    pdf.remove_body(slide)
    columns = []
    for section, key in (('左欄', 'left_title'), ('右欄', 'right_title')):
        lines = pdf.parse(page['raw'].get(section, []))
        if page.get(key):
            lines.insert(0, (0, 'head', str(page[key])))
        if not lines:
            raise bt.PageError('## %s is empty' % section)
        columns.append(lines)
    total, gap, height = 9.2, 0.2, AREA_BOTTOM - AREA_TOP
    best = None
    for step in range(0, 11):  # left column 3.5 .. 5.5 inches
        left = 3.5 + step * 0.2
        fitted = [pdf.fit_lines(c, w, height, 20) for c, w in zip(columns, (left, total - gap - left))]
        score = (all(ok for _, ok in fitted), min(s for s, _ in fitted), -abs(left - 4.5))
        if best is None or score > best[0]:
            best = score, left
    (ok, size, _), left = best
    if not ok:
        pdf.crowded(page)
    pdf.textbox(slide, (0.4, AREA_TOP, left, height), [pdf.paragraph(*i, size=size) for i in columns[0]], '左欄')
    pdf.textbox(slide, (0.4 + left + gap, AREA_TOP, total - gap - left, height),
                [pdf.paragraph(*i, size=size) for i in columns[1]], '右欄')


def draw_text(slide, page, ctx):
    pictures = [PICTURE.search(line) for line in page['raw'].get('插圖', [])]
    pictures = [(tuple(float(v) for v in m.group(1).split(',')), m.group(2)) for m in pictures if m]
    if not pictures:
        return _draw_text(slide, page, ctx)
    bt.set_title(slide, page['title'])
    pdf.remove_body(slide)
    lines = pdf.parse(page['raw'].get('內文', []))
    if not lines:
        raise bt.PageError('## 內文 is empty')
    width = max(5.5, min(box[0] for box, _ in pictures) - 0.55)
    size, ok = pdf.fit_lines(lines, width, AREA_BOTTOM - AREA_TOP, 22)
    if not ok:
        pdf.crowded(page)
    pdf.textbox(slide, (0.45, AREA_TOP, width, AREA_BOTTOM - AREA_TOP),
                [pdf.paragraph(*i, size=size) for i in lines], '內文')
    for (x, y, w, h), name in pictures:
        path = pdf.BASE[0] / name
        if not path.is_file():
            raise bt.PageError('picture not found: %s' % name)
        x, y = min(x, 9.9 - w), min(y, AREA_BOTTOM - h)
        slide.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(w), Inches(h))


def theme_colors(prs):
    """{scheme name: rgb} of the source deck, so copied shapes keep their colours."""
    master = prs.slide_masters[0].part
    theme = next(r._target for r in master.rels.values() if r.reltype.endswith('/theme'))
    root = parse_xml(theme.blob)
    out = {}
    for child in root.find('.//' + qn('a:clrScheme')):
        value = child[0]
        out[child.tag.split('}')[1]] = value.get('val') if value.tag == qn('a:srgbClr') else value.get('lastClr')
    out.update(tx1=out['dk1'], bg1=out['lt1'], tx2=out['dk2'], bg2=out['lt2'])
    return out


def draw_native(slide, page, ctx):
    bt.set_title(slide, page['title'])
    pdf.remove_body(slide)
    path = pdf.BASE[0] / str(page.get('source', ''))
    if not path.is_file():
        raise bt.PageError('source not found: %s' % page.get('source'))
    prs = Presentation(str(path))
    source = prs.slides[int(page.get('page', 1)) - 1]
    shapes = [s for s in source.shapes if not s.is_placeholder and s.shape_type != 13]
    if not shapes:
        raise bt.PageError('the source slide has no drawn shapes')
    colors = theme_colors(prs)

    def visual(shape):
        xfrm = shape._element.find('.//' + qn('a:xfrm'))
        turned = round(int(xfrm.get('rot', 0)) / 5400000) % 2 == 1
        off, ext = xfrm.find(qn('a:off')), xfrm.find(qn('a:ext'))
        x, y = int(off.get('x')), int(off.get('y'))
        w, h = int(ext.get('cx')), int(ext.get('cy'))
        cx, cy = x + w / 2, y + h / 2
        if turned:
            w, h = h, w
        return cx, cy, w, h, turned

    boxes = [visual(s) for s in shapes]
    top = min(cy - h / 2 for _, cy, _, h, _ in boxes)
    bottom = max(cy + h / 2 for _, cy, _, h, _ in boxes)
    sy = min(1.0, (AREA_BOTTOM - AREA_TOP) * EMU / (bottom - top))
    wide = 10.0 * EMU / prs.slide_width
    tree = slide.shapes._spTree
    for shape, (cx, cy, w, h, turned) in zip(shapes, boxes):
        element = copy.deepcopy(shape._element)
        cx, cy = cx * wide, AREA_TOP * EMU + (cy - top) * sy
        w, h = w * wide, h * sy
        if turned:
            w, h = h, w
        xfrm = element.find('.//' + qn('a:xfrm'))
        xfrm.find(qn('a:off')).set('x', str(int(cx - w / 2)))
        xfrm.find(qn('a:off')).set('y', str(int(cy - h / 2)))
        xfrm.find(qn('a:ext')).set('cx', str(int(w)))
        xfrm.find(qn('a:ext')).set('cy', str(int(h)))
        for tag in ('a:rPr', 'a:endParaRPr', 'a:defRPr'):
            for rpr in element.iter(qn(tag)):
                rpr.set('sz', str(max(900, int(int(rpr.get('sz', 1800)) * sy * 0.95 / 100) * 100)))
        for node in element.iter(qn('p:cNvPr'), qn('a:stCxn'), qn('a:endCxn')):
            node.set('id', str(int(node.get('id')) + 1000))
        for scheme in list(element.iter(qn('a:schemeClr'))):
            value = colors.get(scheme.get('val'))
            if value:
                scheme.tag = qn('a:srgbClr')
                scheme.set('val', value)
        tree.append(element)


bt.DRAW['dual'] = draw_dual
bt.DRAW['text'] = draw_text
bt.PROTOTYPE['native'] = bt.THEMES[0][2]
bt.THEMED.add('native')
bt.DRAW['native'] = draw_native

# ---- every extra layout has its own sample page in the template (make_layout_pages.py)

SAMPLE = '示範 '
LAYOUT_PAGES = ('dual', 'text', 'image', 'outline', 'tree', 'columns', 'rows', 'cards',
                'longtable', 'aside', 'native')


def remove_body(slide):
    try:
        shape = bt.body_shape(slide)
    except SystemExit:  # a sample page has no body placeholder left
        return
    shape._element.getparent().remove(shape._element)


def without_samples(draw):
    def wrapped(slide, page, ctx):
        for shape in list(slide.shapes):
            if shape.name.startswith(SAMPLE):
                shape._element.getparent().remove(shape._element)
        draw(slide, page, ctx)
    return wrapped


pdf.remove_body = remove_body
for _number, _name in enumerate(LAYOUT_PAGES, 32):
    bt.PROTOTYPE[_name] = _number
    bt.DRAW[_name] = without_samples(bt.DRAW[_name])

# ---- diagrams kept in the template: page 43 onwards, found by their title

def diagram_page(name):
    wanted = ''.join(name.split())
    for source in bt.TEMPLATE_SLIDES[42:]:
        title = source.shapes.title
        if title is not None and ''.join(title.text_frame.text.split()) == wanted:
            return source
    return None


def replace_intro(element, text):
    body = element.find(qn('p:txBody'))
    first = body.find(qn('a:p'))
    rpr = copy.deepcopy(first.find(qn('a:r') + '/' + qn('a:rPr')))
    rpr.attrib.pop('b', None)
    new = bt.make_para((first.find(qn('a:pPr')), rpr), text)
    for old in body.findall(qn('a:p')):
        body.remove(old)
    body.append(new)


def draw_flow(slide, page, ctx):
    name = str(page.get('name') or page['title'])
    source = diagram_page(name)
    if source is None:
        raise bt.PageError('樣板第 43 頁以後沒有標題為「%s」的流程圖頁' % name)
    bt.set_title(slide, page['title'])
    remove_body(slide)
    words = dict(pdf2.split_cells(s)[:2] for s in pdf2.section(page, '文字') if '|' in s)
    for shape in source.shapes:
        if shape.is_placeholder or shape.name.startswith(SAMPLE):
            continue
        element = copy.deepcopy(shape._element)
        for blip in element.iter(qn('a:blip')):
            rel = source.part.rels[blip.get(qn('r:embed'))]
            blip.set(qn('r:embed'), slide.part.relate_to(rel._target, rel.reltype))
        for node in element.iter(qn('a:t')):
            if node.text and node.text.strip() in words:
                node.text = words[node.text.strip()]
        intro = page['sections'].get('內文', [])
        if shape.name == '內文' and intro:  # ## 內文 replaces the paragraph of the diagram page
            replace_intro(element, ' '.join(bt.items(page, '內文')).strip())
        slide.shapes._spTree.append(element)


_native = bt.DRAW['native']


def draw_native_or_flow(slide, page, ctx):
    """Without the source deck, use the template diagram of the same title."""
    if (pdf.BASE[0] / str(page.get('source', ''))).is_file():
        return _native(slide, page, ctx)
    if diagram_page(page['title']) is None:
        raise bt.PageError('找不到 %s：請把轉換前的原始簡報以這個檔名放在 MD 旁邊' % page.get('source'))
    draw_flow(slide, page, ctx)


bt.DRAW['native'] = draw_native_or_flow
bt.PROTOTYPE['flow'] = bt.THEMES[0][2]
bt.THEMED.add('flow')
bt.DRAW['flow'] = draw_flow

if __name__ == '__main__':
    bt.main()
