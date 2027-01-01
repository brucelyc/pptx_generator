#!/usr/bin/env python3
"""Turn an existing PowerPoint into one Markdown deck for build_template_pptx.py.

  python3 pptx_to_md.py 原稿.pptx 輸出資料夾 [--pictures]

Small pictures on text pages are left out; --pictures keeps them.

Text, levels, list numbers, bold, red and speaker notes are read
from the file itself. A page made of drawn shapes (flow chart) is kept as
layout: native, which copies the shapes from the copy 原稿.pptx in the folder.
"""
import re
import shutil
import sys
import unicodedata
from collections import Counter
from pathlib import Path

from pptx import Presentation
from pptx.oxml.ns import qn

SUBLINE = re.compile(r'(?<=[：；。]) +(?=\d\) |備註：)')
SKIP = ('ftr', 'sldNum', 'dt', 'hdr')
EMU = 914400


def ph_type(shape):
    if not shape.is_placeholder:
        return None
    return shape._element.find('.//' + qn('p:ph')).get('type', 'body')


def lines_of(paragraph):
    """Text of a paragraph split at line breaks, with ** and == markers."""
    out, pieces = [], []

    def flush():
        merged = []
        for text, style in pieces:
            if merged and merged[-1][1] == style:
                merged[-1][0] += text
            else:
                merged.append([text, style])
        line = ''
        for text, (bold, red) in merged:
            core = text.strip()
            if core and (bold or red):
                mark = '==' if red else '**'
                text = text.replace(core, mark + core + mark)
            line += text
        if line.strip():
            out.append(' '.join(line.split()))
        del pieces[:]

    for child in paragraph._p:
        if child.tag == qn('a:br'):
            flush()
        elif child.tag in (qn('a:r'), qn('a:fld')):
            text = (child.findtext(qn('a:t')) or '').replace('\u200b', '')
            text = ''.join(unicodedata.normalize('NFKC', c) if '\uf900' <= c <= '\ufaff' else c
                           for c in text)
            rpr = child.find(qn('a:rPr'))
            bold = rpr is not None and rpr.get('b') == '1'
            color = rpr.find(qn('a:solidFill') + '/' + qn('a:srgbClr')) if rpr is not None else None
            pieces.append((text, (bold, color is not None and color.get('val') == 'FF0000')))
    flush()
    return out


def bullet_of(paragraph, inherited):
    """('char', c) / ('auto', type, start) / None."""
    ppr = paragraph._p.find(qn('a:pPr'))
    if ppr is not None:
        if ppr.find(qn('a:buNone')) is not None:
            return None
        auto = ppr.find(qn('a:buAutoNum'))
        if auto is not None:
            return 'auto', auto.get('type'), int(auto.get('startAt', 1))
        char = ppr.find(qn('a:buChar'))
        if char is not None:
            return 'char', char.get('char')
    return ('char', '•') if inherited else None


def marker(kind, number):
    if kind.startswith('alphaLc'):
        text = chr(ord('a') + (number - 1) % 26)
    elif kind.startswith('alphaUc'):
        text = chr(ord('A') + (number - 1) % 26)
    elif kind.startswith('ea1'):
        text = '一二三四五六七八九十'[(number - 1) % 10]
        return text + '、'
    else:
        text = str(number)
    if kind.endswith('ParenBoth'):
        return '(%s)' % text
    return text + (')' if kind.endswith('ParenR') else '.')


def body_lines(shape, inherited, skip=0):
    """Markdown lines of a text body."""
    out, counters = [], {}
    for paragraph in list(shape.text_frame.paragraphs)[skip:]:
        texts = lines_of(paragraph)
        if not texts:
            continue
        level = paragraph.level
        bullet = bullet_of(paragraph, inherited)
        prefix = ''
        for deeper in [k for k in counters if k > level]:
            del counters[deeper]
        if bullet and bullet[0] == 'auto':
            key = bullet[1], bullet[2]
            last = counters.get(level)
            number = last[1] + 1 if last and last[0] == key else bullet[2]
            counters[level] = key, number
            prefix = marker(bullet[1], number) + ' '
        elif bullet:
            prefix = '◆ ' if bullet[1] in '◆u' else '- '
        depth = level + (1 if bullet and bullet[0] == 'auto' and level == 0 else 0)
        first = SUBLINE.split(texts[0])  # "…： 1) … 2) …" typed as one paragraph
        out.append('  ' * depth + prefix + first[0])
        out += ['  ' * (depth + 1) + t for t in first[1:] + texts[1:]]
    return out


def section(name, lines):
    return '## %s\n%s' % (name, '\n'.join(lines))


def template_diagrams():
    """Titles of the diagram pages (43 onwards) kept in the template."""
    path = Path(__file__).resolve().parent / 'template' / '樣板.pptx'
    if not path.is_file():
        return set()
    return {''.join(s.shapes.title.text_frame.text.split())
            for s in list(Presentation(str(path)).slides)[42:] if s.shapes.title is not None}


def convert(source, folder, keep_pictures=False):
    folder.mkdir(parents=True, exist_ok=True)
    if keep_pictures:
        (folder / 'pictures').mkdir(exist_ok=True)
    shutil.copy(source, folder / '原稿.pptx')
    prs = Presentation(str(source))
    scale = 5.625 * EMU / prs.slide_height  # positions keep their place from the top
    wide = 10.0 * EMU / prs.slide_width
    out, kinds = ['<!-- summary: off -->'], Counter()
    diagrams = template_diagrams()
    for n, slide in enumerate(prs.slides, 1):
        title, bodies, pictures, drawn = '', [], [], []
        for shape in slide.shapes:
            kind = ph_type(shape)
            if kind in SKIP:
                continue
            if kind in ('title', 'ctrTitle'):
                title = shape
            elif shape.shape_type == 13:
                pictures.append(shape)
            elif kind is not None:
                if shape.has_text_frame and shape.text_frame.text.strip():
                    bodies.append(shape)
            else:
                drawn.append(shape)
        bodies.sort(key=lambda s: (s.left or 0))
        name = ' '.join(title.text_frame.text.split()) if title != '' else '（無標題）'
        meta, content = [], []
        heads = [lines_of(p) for p in title.text_frame.paragraphs] if title != '' else []
        heads = [t for group in heads for t in group]
        plain = [t.replace('**', '').replace('==', '') for t in heads]
        if drawn and ''.join(name.split()) in diagrams:
            layout = 'flow'
        elif drawn:
            layout = 'native'
            meta += ['source: 原稿.pptx', 'page: %d' % n]
        elif n == 1 and plain:
            layout, name = 'cover', plain[0]
            if len(plain) > 1:
                content.append('> ' + plain[1])
            content.append(section('講師資訊', ['- ' + t.replace('**', '') for b in bodies
                                                for p in b.text_frame.paragraphs for t in lines_of(p)]))
        elif '章節' in slide.slide_layout.name and len(plain) > 1:
            layout, name = 'chapter', plain[0]
            meta.append('title_lines: %s' % '|'.join(plain[:2]))
            rest = plain[2:] + [t for b in bodies for p in b.text_frame.paragraphs for t in lines_of(p)]
            if rest:
                content.append(section('導語', ['- ' + t for t in rest]))
        elif len(bodies) == 2:
            layout = 'dual'
            for body, side, key in zip(bodies, ('左欄', '右欄'), ('left_title', 'right_title')):
                first = body.text_frame.paragraphs[0]
                head = lines_of(first)
                skip = 0
                if head and head[0].startswith('**') and bullet_of(first, False) is None:
                    meta.append("%s: '%s'" % (key, ' '.join(head).replace('**', '')))
                    skip = 1
                content.append(section(side, body_lines(body, False, skip)))
        else:
            layout = 'text'
            content.append(section('內文', [t for b in bodies for t in body_lines(b, True)]))
        if keep_pictures and pictures and layout == 'text':
            places = []
            for k, pic in enumerate(pictures, 1):
                file = 'p%03d_%d.%s' % (n, k, pic.image.ext)
                (folder / 'pictures' / file).write_bytes(pic.image.blob)
                places.append('![%.2f,%.2f,%.2f,%.2f](pictures/%s)' % (
                    pic.left / EMU * wide, pic.top / EMU * scale,
                    pic.width / EMU * scale, pic.height / EMU * scale, file))
            content.append(section('插圖', places))
        if slide.has_notes_slide:
            notes = [t.strip() for t in slide.notes_slide.notes_text_frame.text.split('\n') if t.strip()]
            if notes:
                content.append(section('講師備註', ['- ' + t for t in notes]))
        kinds[layout] += 1
        out.append('<!-- slide %d -->\n---\nlayout: %s\n%s---\n# %s\n%s\n' % (
            n, layout, ''.join(m + '\n' for m in meta), name, '\n'.join(content)))
    target = folder / (source.stem + '.md')
    target.write_text('\n'.join(out), encoding='utf-8')
    print('OK: %s' % target)
    print(dict(kinds))


if __name__ == '__main__':
    from build_template import VERSION
    print('簡報產生器 %s 版' % VERSION)
    args = [a for a in sys.argv[1:] if a != '--pictures']
    if len(args) != 2:
        raise SystemExit(__doc__)
    convert(Path(args[0]).resolve(), Path(args[1]).resolve(), '--pictures' in sys.argv)
