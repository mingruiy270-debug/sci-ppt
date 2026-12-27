"""Build editable academic slides from an explicit JSON specification."""
import argparse
import json
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

if __package__:
    from .evidence_layout import compose, aspect, margins_for
    from .read_paper import read, check_anchors
else:
    from evidence_layout import compose, aspect, margins_for
    from read_paper import read, check_anchors


def color(value):
    return RGBColor.from_string(value.lstrip('#'))


def build(spec_path, output):
    spec_path = Path(spec_path).resolve()
    spec = json.loads(spec_path.read_text(encoding='utf-8-sig'))
    paper = spec_path.parent / spec['paper'] if spec.get('paper') else None
    manuscript = read(paper) if paper else {}
    prs = Presentation()
    sw, sh = spec.get('size', [13.333333, 7.5])
    if sw < 6 or sh < 4 or sw < sh:
        raise ValueError("Use a landscape presentation of at least 6 x 4 inches")
    if not spec['slides']:
        raise ValueError("No slides in spec")
    prs.slide_width, prs.slide_height = Inches(sw), Inches(sh)
    # Only the automatic frame follows the page size. Author coordinates stay in inches.
    sx, sy = sw / (40 / 3), sh / 7.5
    def frame(x, y, w, h):
        return [x*sx, y*sy, w*sx, h*sy]
    def point(pt):
        return min(1, sx, sy)*pt
    theme = {'font': 'Arial', 'ink': '20292C', 'accent': '167D8D',
             'muted': '526568', 'paper': 'FFFFFF'}
    theme.update(spec.get('theme', {}))
    prs.core_properties.title = spec.get('title', '')
    prs.core_properties.author = spec.get('author', '')

    def text(slide, value, box, size=22, bold=False, fill=None, name='text', middle=False):
        x, y, w, h = box
        shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        shape.name = name
        tf = shape.text_frame
        tf.clear()
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = Inches(0.025)
        tf.margin_top = tf.margin_bottom = Inches(0.015)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE if middle else MSO_ANCHOR.TOP
        for i, line in enumerate(value.split('\n')):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = line
            p.space_after = Pt(0 if middle or i == value.count('\n') else 4)
            for run in p.runs:
                run.font.name = theme['font']
                run.font.size = Pt(size)
                run.font.bold = bold
                run.font.color.rgb = color(fill or theme['ink'])
                ea = OxmlElement('a:ea')
                ea.set('typeface', theme['font'])
                run._r.get_or_add_rPr().append(ea)
        return shape

    def rect(slide, box, fill):
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *[Inches(v) for v in box])
        shape.fill.solid()
        shape.fill.fore_color.rgb = color(fill)
        shape.line.fill.background()
        shape._element.spPr.append(OxmlElement('a:effectLst'))
        return shape

    def picture(slide, item, automatic):
        path = (spec_path.parent / item['path']).resolve()
        if not path.is_file():
            raise FileNotFoundError(path)
        with Image.open(path) as im:
            margins = item.get('_crop') if automatic else None
            if margins is None:
                margins = margins_for(im,item)
            iw, ih = aspect(im,margins), 1
        x, y, w, h = item['box']
        if w<=0 or h<=0:
            raise ValueError(f'Image needs a positive box: {path.name}')
        scale = min(w / iw, h / ih)
        aw, ah = iw * scale, ih * scale
        shape = slide.shapes.add_picture(str(path), Inches(x+(w-aw)/2),
                                        Inches(y+(h-ah)/2), Inches(aw), Inches(ah))
        shape.name = item.get('id', path.stem)
        if any(margins):
            shape.crop_left,shape.crop_top,shape.crop_right,shape.crop_bottom = margins

    for idx, page in enumerate(spec['slides'], 1):
        if page.get('layout'):
            try:
                page = compose(page, spec_path.parent, sw, sh, theme)
            except ValueError as exc:
                raise ValueError(f'Slide {idx}: {exc}') from exc
        elif page.get('insights'):
            raise ValueError(f'Slide {idx}: insights require an automatic layout')
        refs = page.get('anchors', [])
        try:
            check_anchors(manuscript, refs, page.get('anchor_checks'))
        except ValueError as exc:
            raise ValueError(f'Slide {idx}: {exc}') from exc
        if paper and page.get('images') and not (refs or page.get('source')):
            raise ValueError(f'Slide {idx}: provide paper anchors or an external figure source')
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = color(theme['paper'])
        rect(slide, frame(0, 0, 0.11, 7.5), theme['accent'])
        text(slide, page.get('section', ''), frame(0.48, 0.22, 11.8, 0.28), point(12),
             fill=theme['accent'], name='section')
        text(slide, page['title'], page.get('title_box', frame(0.48, 0.64, 12.2, 0.8)),
             page.get('title_size', point(30)), True, name='title')
        for item in page.get('shapes', []):
            if item.get('kind') == 'arrow':
                shape = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,
                                               *[Inches(v) for v in item['box']])
                shape.fill.solid()
                shape.fill.fore_color.rgb = color(item.get('fill', theme['accent']))
                shape.line.fill.background()
                shape._element.spPr.append(OxmlElement('a:effectLst'))
            elif item.get('kind','rectangle') in ('rectangle','rect'):
                shape = rect(slide, item['box'], item.get('fill', 'F0F5F5'))
            else:
                raise ValueError(f"Slide {idx}: unsupported kind {item['kind']!r}")
            if item.get('id'):
                shape.name = item['id']
        for item in page.get('images', []):
            picture(slide, item, page.get('layout'))
        for item in page.get('texts', []):
            text(slide, item['text'], item['box'], item.get('size', 22),
                 item.get('bold', False), item.get('color'), item.get('id', 'body'),
                 item.get('middle', False))
        takeaway = page.get('takeaway')
        if takeaway:
            rect(slide, frame(0.48, 6.58, 12.35, 0.48), theme.get('band', 'EDF5F5'))
            text(slide, takeaway, frame(0.62, 6.63, 12.03, 0.36), point(17), True,
                 fill=theme['accent'], name='takeaway')
        text(slide, page.get('footer', page.get('source', '')), frame(0.48, 7.14, 11.55, 0.29), point(12),
             fill=theme['muted'], name='source')
        text(slide, f'{idx:02d}', frame(12.15, 7.14, 0.88, 0.29), point(12),
             fill=theme['muted'], name='page')
        notes = page.get('notes', '')
        if page.get('source'):
            notes += '\n\nSource: ' + page['source']
        if refs:
            notes += '\n' + paper.name + ' · ' + ', '.join(refs)
        slide.notes_slide.notes_text_frame.text = notes
        for shape in slide.shapes:
            if min(shape.left, shape.top) < 0 or shape.left+shape.width > prs.slide_width+10 or shape.top+shape.height > prs.slide_height+10:
                raise ValueError(f'Slide {idx}: out-of-bounds shape {shape.name}')
    output = Path(output)
    if output.resolve() == spec_path or output.suffix.lower() != '.pptx':
        raise ValueError("Provide a separate .pptx output")
    output.parent.mkdir(parents=True, exist_ok=True)
    prs.save(output)
    reopened = Presentation(output)
    if len(reopened.slides) != len(spec['slides']):
        raise ValueError('Slide count changed on reopen')
    print(f'Saved {output}; {len(reopened.slides)} slides with editable text and notes.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('spec', type=Path)
    parser.add_argument('--output', type=Path, required=True)
    args = parser.parse_args()
    build(args.spec, args.output)
