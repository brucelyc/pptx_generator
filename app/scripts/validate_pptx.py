#!/usr/bin/env python3
"""Validate common OOXML presentation problems without third-party Python modules.
Usage: python3 scripts/validate-pptx.py file.pptx
"""
import posixpath
import re
import sys
import zipfile
from pathlib import Path
from xml.dom import minidom

NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'

def validate(path, verbose=True):
    errors = []
    slide_count = 0
    slide_textboxes = 0
    with zipfile.ZipFile(path, 'r') as z:
        names = z.namelist()
        existing = set(names)
        if len(existing) != len(names):
            errors.append('Duplicate ZIP entry names')
        bad_member = z.testzip()
        if bad_member:
            errors.append('ZIP CRC problem: ' + bad_member)
        if '[Content_Types].xml' not in existing or 'ppt/presentation.xml' not in existing:
            errors.append('Missing required PPTX package parts')
        for name in names:
            if not name.lower().endswith(('.xml', '.rels')):
                continue
            try:
                doc = minidom.parseString(z.read(name))
            except Exception as exc:
                errors.append(f'Invalid XML in {name}: {exc}')
                continue
            if re.fullmatch(r'ppt/slides/slide\d+\.xml',name):
                slide_count += 1
                paragraphs=doc.getElementsByTagNameNS(NS_A,'p')
                for j,p in enumerate(paragraphs):
                    props=[child for child in p.childNodes if child.nodeType==child.ELEMENT_NODE and child.namespaceURI==NS_A and child.localName=='pPr']
                    if len(props)>1:
                        errors.append(f'{name}: paragraph {j} has {len(props)} a:pPr elements (maximum is one)')
                    if props:
                        first=next((c for c in p.childNodes if c.nodeType==c.ELEMENT_NODE), None)
                        if first is not props[0]:
                            errors.append(f'{name}: paragraph {j} has a:pPr after run')
                for tag in ('tcPr', 'bodyPr'):
                    for node in doc.getElementsByTagNameNS(NS_A, tag):
                        anchor = node.getAttribute('anchor')
                        if anchor and anchor not in ('t', 'ctr', 'b', 'just', 'dist'):
                            errors.append(f'{name}: invalid anchor="{anchor}" on a:{tag}')
            if name.endswith('.rels'):
                relationships=doc.getElementsByTagNameNS(NS_REL, 'Relationship')
                if name=='_rels/.rels':
                    base=''
                elif '/_rels/' in name:
                    dr,nm = name.rsplit('/_rels/',1)
                    base=posixpath.join(dr,nm[:-5])
                else:
                    continue
                for relationship in relationships:
                    if relationship.getAttribute('TargetMode')=='External':
                        continue
                    target=relationship.getAttribute('Target').split('#',1)[0]
                    if not target:
                        continue
                    if target.startswith('/'):
                        resolved=posixpath.normpath(target.lstrip('/'))
                    else:
                        resolved=posixpath.normpath(posixpath.join(posixpath.dirname(base),target))
                    if resolved not in existing:
                        errors.append(f'Broken rel: {name} -> {target} (expected {resolved})')
    if verbose:
        print(f'PPTX validation: {path}, {slide_count} slides')
        if errors:
            print(f'FAILED: {len(errors)} problems')
            for err in errors[:40]: print(' -',err)
        else:
            print('OK: ZIP checksums, XML syntax, DrawingML paragraph structure, relationships')
    return errors

if __name__=='__main__':
    if len(sys.argv)!=2:
        sys.exit('Usage: python3 scripts/validate-pptx.py path/to/file.pptx')
    sys.exit(1 if validate(Path(sys.argv[1])) else 0)
