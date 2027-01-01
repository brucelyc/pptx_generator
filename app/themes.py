"""Background packs: backgrounds/<name>/ replaces the template's pictures at build time.

Any file that is missing keeps the picture of the original template.
"""
import io
import re
from pathlib import Path

import yaml
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageOps
from pptx.oxml.ns import qn
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.xmlchemy import OxmlElement

# slot -> [(sample slide number, 'layout' or 'slide')] whose picture it replaces
SLOTS = {'cover': [(1, 'layout')], 'agenda': [(2, 'layout')]}
for _n, (_title, _content) in enumerate(((3, 4), (5, 6), (7, 8), (9, 10)), 1):
    SLOTS['ch%d_title' % _n] = [(_title, 'layout')]
    SLOTS['ch%d_content' % _n] = [(_content, 'layout')]
SLOTS['ch1_title'].append((3, 'slide'))  # chapter 1 also has a picture on the slide itself
SLOTS.update(qa=[(30, 'slide')], thanks=[(31, 'slide')], summary=[(29, 'slide')])
CHAPTER_SLOT = re.compile(r'ch([1-9]\d*)_(title|content)$')  # any number of chapter styles
EXTENSIONS = ('.jpg', '.jpeg', '.png')
SIZE = (1920, 1080)


def roots(app_root):
    return [app_root / 'backgrounds', app_root.parent / 'backgrounds']


def available(app_root):
    names = {}
    for base in roots(app_root):
        if base.is_dir():
            for folder in sorted(base.iterdir()):
                if folder.is_dir():
                    names.setdefault(folder.name, folder)
    return names


def load(app_root, name):
    """(files by slot, settings, warnings) for a pack."""
    packs = available(app_root)
    if name not in packs:
        raise SystemExit('找不到底圖包「%s」。可用的底圖包：%s' % (name, '、'.join(packs) or '（沒有）'))
    files, warnings = {}, []
    for f in sorted(packs[name].iterdir()):
        if f.suffix.lower() in EXTENSIONS:
            if f.stem.lower() in SLOTS or CHAPTER_SLOT.match(f.stem.lower()):
                files[f.stem.lower()] = f
            else:
                warnings.append('不認得的圖檔名稱，已忽略：%s' % f.name)
    settings_file = packs[name] / 'pack.yaml'
    settings = (yaml.safe_load(settings_file.read_text(encoding='utf-8-sig')) or {}) if settings_file.is_file() else {}
    if not files:
        warnings.append('底圖包「%s」沒有任何可用的圖，全部沿用原樣板' % name)
    return files, settings, warnings


def chapter_styles(files):
    """Which chapter styles a pack provides; chapters take turns among them."""
    found = sorted({int(m.group(1)) for m in map(CHAPTER_SLOT.match, files) if m})
    return found or [1, 2, 3, 4]  # no chapter pictures: the template's four


def picture_of(prs, number, where):
    slide = prs.slides[number - 1]
    owner = slide if where == 'slide' else slide.slide_layout
    pic = owner._element.find(qn('p:cSld') + '/' + qn('p:spTree') + '/' + qn('p:pic'))
    if pic is None:
        raise SystemExit('Template has no picture on sample slide %d (%s)' % (number, where))
    return owner.part, pic


def replace_picture(prs, part, pic, data):
    """Point a picture at new image bytes, removing crop and effects of the old one."""
    blip = pic.find(qn('p:blipFill') + '/' + qn('a:blip'))
    old = blip.get(qn('r:embed'))
    holder = prs.slides[0].part  # only used to create the image part; sample slides are removed later
    image_part = holder.get_or_add_image_part(io.BytesIO(data))[0]
    blip.set(qn('r:embed'), part.relate_to(image_part, RT.IMAGE))
    for child in list(blip):
        blip.remove(child)
    crop = pic.find(qn('p:blipFill') + '/' + qn('a:srcRect'))
    if crop is not None:
        crop.getparent().remove(crop)
    if blip.get(qn('r:embed')) != old:
        part.rels.pop(old)


def jpeg(image):
    out = io.BytesIO()
    image.convert('RGB').save(out, 'JPEG', quality=90, subsampling=0)
    return out.getvalue()


def open_image(path):
    try:
        image = ImageOps.exif_transpose(Image.open(str(path))).convert('RGBA')
    except (OSError, ValueError) as error:
        raise SystemExit('無法讀取圖片 %s：%s' % (path.name, error))
    return image


def full_page(path):
    """Crop to 16:9, scale to 1920x1080 and flatten on white."""
    image = ImageOps.fit(open_image(path), SIZE, Image.LANCZOS)
    flat = Image.new('RGBA', SIZE, 'white')
    flat.alpha_composite(image)
    return flat


def apply(prs, files):
    """Replace the template pictures for every slot the pack provides."""
    for slot, path in files.items():
        for number, where in SLOTS.get(slot, ()):  # styles past the fourth: see add_style
            part, pic = picture_of(prs, number, where)
            if slot == 'summary':  # a cut-out figure: keep transparency and proportions
                image = open_image(path)
                xfrm = pic.find(qn('p:spPr') + '/' + qn('a:xfrm'))
                off, ext = xfrm.find(qn('a:off')), xfrm.find(qn('a:ext'))
                x, y, w, h = int(off.get('x')), int(off.get('y')), int(ext.get('cx')), int(ext.get('cy'))
                scale = min(w / image.width, h / image.height)
                nw, nh = int(image.width * scale), int(image.height * scale)
                off.set('x', str(x + w - nw))
                off.set('y', str(y + h - nh))
                ext.set('cx', str(nw))
                ext.set('cy', str(nh))
                image.thumbnail((900, 900), Image.LANCZOS)
                out = io.BytesIO()
                image.save(out, 'PNG')
                replace_picture(prs, part, pic, out.getvalue())
            else:
                replace_picture(prs, part, pic, jpeg(full_page(path)))


def copy_layout(prs, layout, label):
    """A second layout like this one, so that it can carry its own picture."""
    source = layout.part
    part = type(source).load(partname=source.package.next_partname('/ppt/slideLayouts/slideLayout%d.xml'),
                             content_type=source.content_type, package=source.package, blob=source.blob)
    ids = {rid: part.relate_to(rel._target, rel.reltype) for rid, rel in list(source.rels.items())}
    for node in part._element.iter():
        for key, value in node.attrib.items():
            if key.startswith(qn('r:id')[:-2]) and value in ids:
                node.set(key, ids[value])
    part._element.find(qn('p:cSld')).set('name', label)
    master = layout.slide_master
    entries = master._element.find(qn('p:sldLayoutIdLst'))
    used = [int(e.get('id')) for m in prs.slide_masters
            for e in m._element.find(qn('p:sldLayoutIdLst'))]
    used += [int(e.get('id')) for e in prs.part._element.find(qn('p:sldMasterIdLst'))]
    entry = OxmlElement('p:sldLayoutId')
    entry.set('id', str(max(used) + 1))
    entry.set(qn('r:id'), master.part.relate_to(part, RT.SLIDE_LAYOUT))
    entries.append(entry)
    return part


def add_style(prs, slide, path, label, opacity=0, box_in=None, soft_in=None, baked_name=None):
    """Give a cloned sample slide its own layout and the picture of an extra style."""
    layout = copy_layout(prs, slide.slide_layout, label)
    for rel in slide.part.rels.values():
        if rel.reltype == RT.SLIDE_LAYOUT:
            rel._target = layout
    if path is None:  # keeps the picture of the style it was copied from
        return
    data = jpeg(full_page(path))
    for owner, element in ((layout, layout._element), (slide.part, slide._element)):
        pic = element.find(qn('p:cSld') + '/' + qn('p:spTree') + '/' + qn('p:pic'))
        if pic is None:
            continue
        replace_picture(prs, owner, pic, data)
        if opacity and owner is layout:
            xfrm = pic.find(qn('p:spPr') + '/' + qn('a:xfrm'))
            off, ext = xfrm.find(qn('a:off')), xfrm.find(qn('a:ext'))
            frame = (int(off.get('x')), int(off.get('y')), int(ext.get('cx')), int(ext.get('cy')))
            replace_picture(prs, owner, pic, bake(data, frame, opacity, box_in, soft_in))
            pic.find(qn('p:nvPicPr') + '/' + qn('p:cNvPr')).set('name', baked_name)


def bake(blob, frame, opacity, box_in, soft_in):
    """Blend the soft-edged white block into a picture placed at frame (EMU)."""
    image = Image.open(io.BytesIO(blob)).convert('RGBA')
    flat = Image.new('RGBA', image.size, 'white')
    flat.alpha_composite(image)
    fx, fy, fw, fh = frame
    sx, sy = image.width / fw, image.height / fh
    left, top, width, height = (v * 914400 for v in box_in)
    soft = soft_in * 914400
    box = ((left + soft - fx) * sx, (top + soft - fy) * sy,
           (left + width - soft - fx) * sx, (top + height - soft - fy) * sy)
    mask = Image.new('L', image.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle(box, radius=soft * sx, fill=round(255 * opacity / 100))
    mask = mask.filter(ImageFilter.GaussianBlur(soft * sx / 2))
    return jpeg(Image.composite(Image.new('RGB', image.size, 'white'), flat.convert('RGB'), mask))


def bake_content(prs, opacity, box_in, soft_in, name):
    """Flatten the white block into the four chapter content backgrounds."""
    for slot in ('ch1_content', 'ch2_content', 'ch3_content', 'ch4_content'):
        part, pic = picture_of(prs, *SLOTS[slot][0])
        xfrm = pic.find(qn('p:spPr') + '/' + qn('a:xfrm'))
        off, ext = xfrm.find(qn('a:off')), xfrm.find(qn('a:ext'))
        frame = (int(off.get('x')), int(off.get('y')), int(ext.get('cx')), int(ext.get('cy')))
        blob = part.rels[pic.find(qn('p:blipFill') + '/' + qn('a:blip')).get(qn('r:embed'))]._target.blob
        replace_picture(prs, part, pic, bake(blob, frame, opacity, box_in, soft_in))
        pic.find(qn('p:nvPicPr') + '/' + qn('p:cNvPr')).set('name', name)


def export(prs, folder):
    """Write the template's own pictures as a pack, as a starting point for new ones."""
    folder.mkdir(parents=True, exist_ok=False)
    for slot, targets in SLOTS.items():
        part, pic = picture_of(prs, *targets[-1])
        blob = part.rels[pic.find(qn('p:blipFill') + '/' + qn('a:blip')).get(qn('r:embed'))]._target.blob
        if slot == 'summary':
            (folder / 'summary.png').write_bytes(blob)
        else:
            image = Image.open(io.BytesIO(blob)).convert('RGBA')
            flat = Image.new('RGBA', image.size, 'white')
            flat.alpha_composite(image)
            (folder / (slot + '.jpg')).write_bytes(jpeg(flat))
