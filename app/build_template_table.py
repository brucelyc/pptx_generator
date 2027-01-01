#!/usr/bin/env python3
"""build_template.py plus flexible tables (the original program is not changed).

  - ## 表格 may have 2-6 columns (5 or 6 columns use the full slide width)
  - more than 5 data rows are split over several pages, header repeated

Same command line as build_template.py:
  python3 build_template_table.py --content 我的課程.md --out output/表格版.pptx
"""
import copy
import math

from pptx.oxml.ns import qn
from pptx.util import Inches

import build_template as bt

MAX_ROWS = 5                      # data rows on one page
MIN_COLS, MAX_COLS = 2, 6
AREA_HEIGHT = Inches(3.156)       # space the sample table occupies
HEAD_HEIGHT = Inches(0.8586)
ROW_HEIGHT = Inches(0.766)
NARROW_WIDTH = Inches(5.2)        # beside the illustration
WIDE_WIDTH = Inches(9.0)          # 5-6 columns: the illustration is removed

_close_chapters = bt.close_chapters
_auto_summary = bt.auto_summary


def split_tables(pages):
    out = []
    for page in pages:
        rows = bt.table_rows(page) if page['layout'] == 'table' else []
        if len(rows) - 1 <= MAX_ROWS:
            out.append(page)
            continue
        head, data = rows[0], rows[1:]
        parts = math.ceil(len(data) / MAX_ROWS)
        start = 0
        for n in range(parts):
            take = math.ceil((len(data) - start) / (parts - n))  # spread evenly
            part = dict(page, sections=dict(page['sections']), base_title=page['title'],
                        title='%s（%d/%d）' % (page['title'], n + 1, parts))
            part['sections']['表格'] = ['| %s |' % ' | '.join(r) for r in [head] + data[start:start + take]]
            if n:
                part['sections'].pop('講師備註', None)
                part.pop('after_summary', None)
            out.append(part)
            start += take
    return out


def auto_summary(chapter_pages):
    """Do not list the parts of one split table as separate key points."""
    seen, unique = set(), []
    for page in chapter_pages:
        title = page.get('base_title', page['title'])
        if title not in seen:
            seen.add(title)
            unique.append(dict(page, title=title))
    return _auto_summary(unique)


def resize_grid(tbl, columns, rows):
    """Make the sample table columns x rows, reusing the styles of its cells."""
    def pick(j, count, have):
        return 0 if j == 0 else have - 1 if j == count - 1 else min(1, have - 1)

    trs = tbl.findall(qn('a:tr'))
    while len(trs) < rows:
        clone = copy.deepcopy(trs[-1])
        trs[-1].addnext(clone)
        trs.append(clone)
    for tr in trs[rows:]:
        tbl.remove(tr)
    for tr in trs[:rows]:
        cells = tr.findall(qn('a:tc'))
        new = [copy.deepcopy(cells[pick(j, columns, len(cells))]) for j in range(columns)]
        for cell in cells:
            tr.remove(cell)
        for j, cell in enumerate(new):
            tr.insert(j, cell)
    grid = tbl.find(qn('a:tblGrid'))
    cols = grid.findall(qn('a:gridCol'))
    new = [copy.deepcopy(cols[pick(j, columns, len(cols))]) for j in range(columns)]
    for col in cols:
        grid.remove(col)
    for col in new:
        grid.append(col)


def draw_table(slide, page, ctx):
    bt.set_title(slide, page['title'])
    rows = bt.table_rows(page)
    columns = len(rows[0]) if rows else 0
    if len(rows) < 2 or not MIN_COLS <= columns <= MAX_COLS or any(len(r) != columns for r in rows):
        raise bt.PageError('## 表格 needs a header plus data rows, %d-%d columns, '
                           'the same number in every row' % (MIN_COLS, MAX_COLS))
    bt.heading(slide, page, '圖表標題')
    frame = bt.tables(slide)[0]
    resize_grid(frame.table._tbl, columns, len(rows))
    width = NARROW_WIDTH
    if columns > 4:
        width = WIDE_WIDTH
        for shape in list(slide.shapes):
            if shape.shape_type == 6 and shape.left > Inches(5):  # illustration group
                shape._element.getparent().remove(shape._element)
    data = len(rows) - 1
    row_height = min(ROW_HEIGHT, int((AREA_HEIGHT - HEAD_HEIGHT) / data))
    frame.width, frame.height = int(width), int(HEAD_HEIGHT + row_height * data)
    col_width = int(width / columns)
    for col in frame.table.columns:
        col.width = col_width
    for i, row in enumerate(rows):
        height = HEAD_HEIGHT if i == 0 else row_height
        frame.table.rows[i].height = int(height)
        for j, value in enumerate(row):
            bt.set_cell(frame.table.cell(i, j), value, 16, col_width, int(height))


bt.DRAW['table'] = draw_table
bt.close_chapters = lambda pages: _close_chapters(split_tables(pages))
bt.auto_summary = auto_summary

if __name__ == '__main__':
    bt.main()
