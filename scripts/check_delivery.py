"""Compact structural checks; visual fidelity and application reopening remain separate."""
import argparse
import json
import zipfile
from itertools import combinations
from pathlib import Path
from xml.etree import ElementTree as ET


def native_inventory(path):
    """Keep the legacy filename-to-native-ID API for callers using original files."""
    ns = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main'}
    with zipfile.ZipFile(path) as archive:
        return {name: {node.get('id') for node in ET.fromstring(archive.read(name)).findall(
                './/p:sp/p:nvSpPr/p:cNvPr', ns)}
                for name in archive.namelist()
                if name.startswith('ppt/slides/slide') and name.endswith('.xml')}


def inventory(deck):
    # A slide's package filename can change when slides are reordered.
    result = {}
    for slide in deck.slides:
        result[slide.slide_id] = {(node.tag.rsplit('}',1)[-1], node[0][0].get('id'))
            for node in slide._element.xpath('.//p:sp | .//p:cxnSp | .//p:graphicFrame | .//p:pic')}
    return result


def cropped_edges(shape):
    """Identify internal crop boundaries crossing dark foreground pixels."""
    from PIL import Image
    from io import BytesIO
    crops = shape.crop_left,shape.crop_top,shape.crop_right,shape.crop_bottom
    if not any(v!=0 for v in crops):
        return []
    with Image.open(BytesIO(shape.image.blob)) as im:
        w,h = im.size
        x,y = round(w*crops[0]),round(h*crops[1])
        r,b = round(w*(1-crops[2])),round(h*(1-crops[3]))
        if not (0<=x<r<=w and 0<=y<b<=h):
            return ['outside source']
        result = []
        for side,coord,limit in [('left',x,w),('right',r,w),('top',y,h),('bottom',b,h)]:
            if not 0 < coord < limit:
                continue
            vertical = side in ('left','right')
            edges=[]
            for j in (coord-1,coord):
                pixels = im.crop((j,y,j+1,b) if vertical else (x,j,r,j+1))
                if 'A' in pixels.getbands() or 'transparency' in pixels.info:
                    pixels = Image.alpha_composite(Image.new('RGBA', pixels.size,'white'),pixels.convert('RGBA'))
                edges.append(pixels.convert('L').tobytes())
            if any(a<190 and bval<190 for a,bval in zip(*edges)):
                result.append(side)
        return result


def layout_objects(shapes, frame=(0,0,1,1)):
    """Map unrotated nested group coordinates to slide EMUs."""
    from pptx.oxml.ns import qn
    ox,oy,sx,sy = frame
    for shape in shapes:
        if None in (shape.left,shape.top,shape.width,shape.height):
            continue
        x,y = ox+sx*shape.left,oy+sy*shape.top
        w,h = sx*shape.width,sy*shape.height
        if not hasattr(shape,'shapes'):
            yield shape,(x,y,w,h)
            continue
        xf = shape._element.grpSpPr.xfrm
        if xf is None or shape.rotation or xf.get('flipH') in ('1','true') or xf.get('flipV') in ('1','true'):
            yield shape,None
            continue
        offset,extent = xf.find(qn('a:chOff')),xf.find(qn('a:chExt'))
        if offset is None or extent is None or not extent.cx or not extent.cy:
            yield shape,None
            continue
        ax,ay = w/extent.cx,h/extent.cy
        yield from layout_objects(shape.shapes,(x-ax*offset.x,y-ay*offset.y,ax,ay))


def layout_issues(slide, page, width, height, panel_edges=False):
    """Flag candidates for review, ignoring backgrounds and small incidental intersections."""
    items, figures = [], []
    for shape,box in layout_objects(slide.shapes):
        if box is None:
            yield f'Slide {page}: inspect transformed group manually: {shape.name}#{shape.shape_id}'
            continue
        picture = shape.shape_type == 13
        if not picture and not (shape.has_text_frame and shape.text.strip()):
            continue
        x,y,w,h = box[0]/width,box[1]/height,box[2]/width,box[3]/height
        tag = f'{shape.name}#{shape.shape_id}'
        if min(x,y)<-.002 or max(x+w,y+h)>1.002:
            yield f'Slide {page}: outside page: {tag}'
        if w*h <= 0:
            continue
        if picture:
            figures.append(w*h)
            if panel_edges:
                try:
                    sides = cropped_edges(shape)
                    if sides:
                        yield f'Slide {page}: inspect cropped edge of {tag}: {", ".join(sides)}'
                except (OSError, ValueError, AttributeError, ImportError) as exc:
                    yield f'Slide {page}: crop not inspected for {tag}: {exc}'
        if not picture and shape.name not in ('page','source','section','source-footer','back-to-qa'):
            if any(r.text.strip() and r.font.size and r.font.size.pt < 16
                   for p in shape.text_frame.paragraphs for r in p.runs):
                yield f'Slide {page}: review small text: {tag}'
        items.append((tag,x,y,x+w,y+h,w*h))
    if figures and sum(figures)<.20 and max(figures)<.15:
        yield f'Slide {page}: pictures cover only {sum(figures):.0%}; check projection scale'
    if items and sum(item[-1] for item in items)<.28:
        yield f'Slide {page}: sparse text/picture coverage; review whitespace'
    for a,b in combinations(items,2):
        ix = min(a[3],b[3])-max(a[1],b[1])
        iy = min(a[4],b[4])-max(a[2],b[2])
        if ix>.004 and iy>.004 and ix*iy > .12*min(a[5],b[5]):
            yield f'Slide {page}: possible overlap: {a[0]} / {b[0]}'


def check(pptx, components=None, baseline=None, layout=False, panel_edges=False, guide=None):
    errors, warnings = [], []
    counts = {'slides': 0, 'text_runs': 0, 'components': 0}
    try:
        from pptx import Presentation
        deck = Presentation(pptx)
        slides = list(deck.slides)
        counts['slides'] = len(slides)
        counts['hidden'] = sum(s._element.get('show') in ('0','false') for s in slides)
        if not slides or counts['hidden'] == len(slides):
            errors.append('No visible slides')
        for i,slide in enumerate(slides,1):
            counts['text_runs'] += sum(bool(n.text) for n in slide._element.xpath('.//a:t'))
            if layout or panel_edges:
                warnings.extend(layout_issues(slide,i,deck.slide_width,deck.slide_height,panel_edges))
        with zipfile.ZipFile(pptx) as archive:
            from posixpath import dirname, join, normpath
            from urllib.parse import unquote
            files = set(archive.namelist())
            for rel in (p for p in files if p.endswith('.rels')):
                for link in ET.fromstring(archive.read(rel)):
                    if link.get('TargetMode')=='External':
                        continue
                    target = unquote(link.attrib['Target'].split('#')[0])
                    member = normpath(join(dirname(dirname(rel)),target)).lstrip('/')
                    if target and member not in files:
                        errors.append(f'Broken relationship: {rel} -> {member}')
    except Exception as exc:
        errors.append(f'Cannot read presentation: {type(exc).__name__}: {exc}')
    if guide is not None and not errors:
        try:
            if __package__:
                from .prepare_defense import guide_issues
            else:
                from prepare_defense import guide_issues
            errors.extend(guide_issues(deck,guide))
        except (OSError, UnicodeError, ValueError, AttributeError, KeyError) as exc:
            errors.append(f'Cannot verify guide: {exc}')
    if baseline and not errors:
        try:
            before, after = inventory(Presentation(baseline)), inventory(deck)
            missing = sum(len(ids - after.get(page, set())) for page, ids in before.items())
            if before.keys()-after.keys():
                errors.append('Missing baseline slide IDs')
            if missing:
                errors.append(f'{missing} baseline native shape IDs missing: inspect for raster replacement or ID rewrite')
        except Exception as exc:
            errors.append(f'Baseline check failed: {exc}')
    if components:
        if not components.is_dir():
            errors.append('Components directory missing')
        else:
            files = list(components.rglob('*'))
            counts['components'] = len([p for p in files if p.suffix.lower() == '.png'])
            try:
                from PIL import Image
            except ImportError:
                Image = None
            for path in files:
                try:
                    if path.suffix.lower() == '.svg':
                        root = ET.parse(path).getroot()
                        if root.tag.split('}')[-1] != 'svg':
                            errors.append(f'{path.name}: invalid SVG root')
                        if any(n.tag.split('}')[-1] in ('image', 'foreignObject') for n in root.iter()):
                            errors.append(f'{path.name}: not pure vector')
                        if not path.with_suffix('.png').exists():
                            errors.append(f'{path.name}: PNG companion missing')
                    elif path.suffix.lower() == '.png':
                        if Image is None:
                            warnings.append('Transparency unverified: Pillow unavailable')
                            continue
                        with Image.open(path) as im:
                            im.load()
                            alpha = im.convert('RGBA').getchannel('A').getextrema()
                            if alpha[0] == 255:
                                errors.append(f'{path.name}: no transparent pixels')
                            elif alpha[1] == 0:
                                errors.append(f'{path.name}: fully invisible')
                except (OSError, ET.ParseError, ValueError) as exc:
                    errors.append(f'{path.name}: {exc}')
    return {'status': 'FAIL' if errors else ('UNVERIFIED' if warnings else 'PASS'),
            'counts': counts, 'errors': errors, 'warnings': sorted(set(warnings))}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--pptx', type=Path, required=True)
    parser.add_argument('--components', type=Path)
    parser.add_argument('--details', action='store_true')
    parser.add_argument('--guide',type=Path,help='Verify a prepare_defense Markdown guide against the final PPTX')
    parser.add_argument('--layout', action='store_true', help='Review text/picture bounds, scale and overlaps')
    parser.add_argument('--baseline', type=Path, help='Optional pre-grouping PPTX; detect native object loss, not visual fidelity')
    parser.add_argument('--panel-edges',action='store_true',help='Include layout checks and flag crops crossing dark pixels; inspect each flag visually')
    args = parser.parse_args()
    result = check(args.pptx, args.components, args.baseline, args.layout, args.panel_edges, args.guide)
    if args.details:
        print(json.dumps(result, ensure_ascii=True, indent=2))
    else:
        print(f"{result['status']}: {result['counts']['slides']} slides; "
              f"{result['counts']['components']} PNG assets. Structural checks only.")
        for issue in (result['errors'] + result['warnings'])[:6]:
            print(issue)
        if len(result['errors']) + len(result['warnings']) > 6:
            print('More issues: use --details')
    return 1 if result['errors'] else (2 if result['warnings'] else 0)


if __name__ == '__main__':
    raise SystemExit(main())
