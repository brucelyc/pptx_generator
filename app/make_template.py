#!/usr/bin/env python3
"""Bake the white block into the four chapter backgrounds and save a new template.

PDF viewers composite transparency differently (the soft-edged shape can look grey on
an iPad); a flattened picture looks the same everywhere. Needs python-pptx and Pillow.

  python3 make_template.py [--opacity 78]
"""
import argparse
import io
from pathlib import Path

from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

from themes import bake
from build_template import BAKED_NAME, PANEL_BOX, PANEL_OPACITY, PANEL_SOFT, THEMES

ROOT = Path(__file__).resolve().parent


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--template', default=str(ROOT / 'template' / '樣板.pptx'))
    ap.add_argument('--out', default=str(ROOT / 'template' / '樣板_合成底圖.pptx'))
    ap.add_argument('--opacity', type=int, default=PANEL_OPACITY, choices=range(1, 101), metavar='1-100')
    args = ap.parse_args()
    if Path(args.out).resolve() == Path(args.template).resolve():
        raise SystemExit('Choose a different file name for the new template')

    prs = Presentation(args.template)
    for _, _, content_slide in THEMES:
        layout = prs.slides[content_slide - 1].slide_layout
        pic = layout._element.find(qn('p:cSld') + '/' + qn('p:spTree') + '/' + qn('p:pic'))
        blip = pic.find(qn('p:blipFill') + '/' + qn('a:blip'))
        if pic.find(qn('p:blipFill') + '/' + qn('a:srcRect')) is not None and \
                pic.find(qn('p:blipFill') + '/' + qn('a:srcRect')).attrib:
            raise SystemExit('Cropped background is not supported: %s' % layout.name)
        xfrm = pic.find(qn('p:spPr') + '/' + qn('a:xfrm'))
        off, ext = xfrm.find(qn('a:off')), xfrm.find(qn('a:ext'))
        frame = (int(off.get('x')), int(off.get('y')), int(ext.get('cx')), int(ext.get('cy')))
        old = blip.get(qn('r:embed'))
        data = io.BytesIO(bake(layout.part.rels[old]._target.blob, frame, args.opacity, PANEL_BOX, PANEL_SOFT))
        image_part = prs.slides[0].part.get_or_add_image_part(data)[0]
        blip.set(qn('r:embed'), layout.part.relate_to(image_part, RT.IMAGE))
        layout.part.drop_rel(old)
        for child in list(blip):
            blip.remove(child)
        pic.find(qn('p:nvPicPr') + '/' + qn('p:cNvPr')).set('name', BAKED_NAME)
    # get_or_add_image_part was used only to create the parts
    used = {v for n in prs.slides[0]._element.iter() for k, v in n.attrib.items() if k == qn('r:embed')}
    for rid, rel in list(prs.slides[0].part.rels.items()):
        if rel.reltype == RT.IMAGE and rid not in used:
            prs.slides[0].part.rels.pop(rid)
    prs.save(args.out)
    print('OK: %s' % args.out)


if __name__ == '__main__':
    main()
