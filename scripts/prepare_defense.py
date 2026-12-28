"""Turn a reviewed PPTX and a timed outline into a defense copy with linked backup slides."""
import argparse
from io import BytesIO
import json
import re
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

GUIDE_NAVIGATION = '点击问题跳转至备答页，点击返回按钮回到本页。'


def label(slide, name, text, box, size, font, color, fill=None, centered=False):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *[Inches(x) for x in box])
    shape.name = name
    shape.line.fill.background()
    shape._element.spPr.append(OxmlElement('a:effectLst'))
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        shape.fill.background()
    tf = shape.text_frame
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(.04)
    tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER if centered else PP_ALIGN.LEFT
    p.space_before = p.space_after = Pt(0)
    run = p.add_run()
    run.text = text
    run.font.size, run.font.name, run.font.bold = Pt(size), font, True
    run.font.color.rgb = RGBColor.from_string(color)
    ea = OxmlElement('a:ea')
    ea.set('typeface', font)
    run._r.get_or_add_rPr().append(ea)
    return shape


def title(slide):
    """Prefer explicit title objects, including native groups in school templates."""
    def find(shapes):
        for shape in shapes:
            if (shape.has_text_frame and shape.name in ('title','slide-title','cover-title')
                    and shape.text.strip()):
                return ' '.join(shape.text.split())
        for shape in shapes:
            if hasattr(shape,'shapes'):
                nested = find(shape.shapes)
                if nested:
                    return nested
        return ''
    name = find(slide.shapes)
    placeholder = slide.shapes.title
    return name or (' '.join(placeholder.text.split()) if placeholder is not None else '')


def guide_issues(deck, guide):
    """Check an exported sci-ppt guide against final slide order, titles and notes."""
    raw = Path(guide).read_text(encoding='utf-8-sig')
    headings = list(re.finditer(r'^(#{2,3}) (\d+)\u3000([^\n]*)$', raw, re.M))
    slides = list(deck.slides)
    if len(headings) != len(slides):
        yield f'Guide has {len(headings)} entries for {len(slides)} slides'
    def compact(text):
        return ' '.join(text.split())
    extra = 0
    elapsed = 0
    for i,(slide,heading) in enumerate(zip(slides,headings),1):
        label,number,topic = heading.groups()
        body = raw[heading.end():headings[i].start() if i<len(headings) else None].strip()
        hidden = slide._element.get('show') in ('0','false')
        if (label=='###') != hidden:
            yield f'Slide {i}: guide disagrees with slide visibility'
        if label=='###':
            extra += 1
            match = re.fullmatch(r'(.*?)　·　放映文件第 (\d+) 页',topic)
            if not match or int(match[2]) != i or int(number) != extra:
                yield f'Slide {i}: invalid backup number or target in guide'
            if match:
                topic = match[1]
        elif int(number) != i:
            yield f'Slide {i}: incorrect guide number'
        menu = next((o for o in slide.shapes if o.name=='discussion' and o.has_text_frame),None)
        is_menu = any(o.name.startswith('qa-') and o.click_action.target_slide is not None
                      for o in slide.shapes)
        expected = menu.text if is_menu and menu is not None else title(slide)
        if expected and compact(topic) != compact(expected):
            yield f'Slide {i}: guide title does not match deck'
        if not topic.strip():
            yield f'Slide {i}: missing guide title'
        if is_menu:
            body = body.removesuffix(GUIDE_NAVIGATION).strip()
        else:
            meta,sep,body = body.partition('\n')
            if not sep or not re.search(r'(?:^|　·　)(?:来源　\S|原页 \d+$)',meta):
                yield f'Slide {i}: missing guide source line'
            if not hidden:
                time = re.match(r'^(\d+):([0-5]\d)–(\d+):([0-5]\d)　·　',meta)
                if not time:
                    yield f'Slide {i}: missing or invalid guide time'
                else:
                    mm,ss,em,es = map(int,time.groups())
                    if mm*60+ss != elapsed or em*60+es <= mm*60+ss:
                        yield f'Slide {i}: non-contiguous or invalid guide time'
                    elapsed = em*60+es
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ''
        if not notes.strip():
            yield f'Slide {i}: empty speaker notes'
        elif compact(body) != compact(notes):
            yield f'Slide {i}: guide text does not match speaker notes'
    if extra:
        try:
            assert_navigation(deck,len(slides)-extra-1,extra)
        except (ValueError, StopIteration, KeyError, IndexError, AttributeError):
            yield 'Check the discussion slide and return links for all backup slides'


def clock(seconds):
    return f'{seconds//60:02d}:{seconds%60:02d}'


def build(prs, plan, output, guide=None):
    """Preserve original slides and their media. Plan numbers refer to the input order."""
    original = list(prs.slides)
    main, extra = plan['main'], plan.get('backup', [])
    if not isinstance(main,list) or not isinstance(extra,list) or any(
            not isinstance(item,(list,tuple)) or len(item)!=2 for item in main+extra):
        raise ValueError('Expected main and backup lists of pairs')
    if not main or any(type(sec) is not int or sec <= 0 for _,sec in main):
        raise ValueError('main must contain [slide, positive seconds] pairs')
    order = [i for i,_ in main+extra]
    if any(type(i) is not int for i in order) or sorted(order) != list(range(1,len(original)+1)):
        raise ValueError('Assign each original slide exactly once to main or backup')
    if any(not isinstance(text,str) or not text.strip() for _,text in extra):
        raise ValueError('Each backup needs a short navigation label')
    total = sum(sec for _,sec in main)
    if 'minutes' in plan and (type(plan['minutes']) not in (int,float) or not plan['minutes']>0):
        raise ValueError('minutes must be a positive number')
    if 'minutes' in plan and total > plan['minutes']*60:
        raise ValueError(f'Talk time {clock(total)} exceeds the requested time budget')
    if len(extra) > 12:
        raise ValueError('Use up to 12 backup pages or author a custom multi-page index')
    if prs._element.xpath('.//*[local-name()="sectionLst"]') and (extra or order != sorted(order)):
        raise ValueError('Reordering decks with PowerPoint sections requires manual section updates')
    w,h = prs.slide_width/914400, prs.slide_height/914400
    font, accent = plan.get('font','Microsoft YaHei'), plan.get('accent','285293')
    k = min(w/(40/3), h/7.5)
    def box(x,y,a,b):
        return [x*w,y*h,a*w,b*h]
    entries = [f'# {plan.get("title","答辩讲稿")}', '',
               f'主讲 {len(main)} 页，预计 {clock(total)}。另有 {len(extra)} 页备答。', '']
    sources = plan.get('sources', {})
    valid_sources = {str(i) for i in order}
    if not isinstance(sources, dict) or any(str(key) not in valid_sources
            or not isinstance(val,str) or not val.strip() for key,val in sources.items()):
        raise ValueError('sources must map an original slide number to a short source citation')
    if plan.get('source_note'):
        entries.extend([plan['source_note'],''])
    def cite(num):
        ref = sources.get(str(num),sources.get(num))
        return '来源　'+' '.join(ref.strip().splitlines()) if ref else f'原页 {num}'
    # python-pptx has no public slide move API. Move only index elements,
    # keeping the presentation relationships, notes and media intact.
    ids = prs.slides._sldIdLst
    old = list(ids)
    for number in order:
        ids.append(old[number-1])
    for j,num in enumerate(order):
        slide = original[num-1]
        slide._element.set('show', '1' if j < len(main) else '0')
        # Only renumber explicit, single-run numeric footers.
        for s in slide.shapes:
            if s.name == 'page' and s.has_text_frame and s.text.isdecimal():
                runs = s.text_frame.paragraphs[0].runs
                if len(runs)==1:
                    runs[0].text = f'{j+1+(j>=len(main)):02}'
    elapsed = 0
    for j,(num,sec) in enumerate(main,1):
        slide = original[num-1]
        entries.extend([f'## {j:02}　{title(slide)}', '',
                        f'{clock(elapsed)}–{clock(elapsed+sec)}　·　{cite(num)}', '',
                        slide.notes_slide.notes_text_frame.text, ''])
        elapsed += sec
    if extra:
        layout = plan.get('menu_layout')
        if layout is None:
            layout = min(range(len(prs.slide_layouts)),
                         key=lambda i:len(prs.slide_layouts[i].placeholders))
        menu = prs.slides.add_slide(prs.slide_layouts[layout])
        ids.insert(len(main), ids[-1])
        menu.background.fill.solid()
        menu.background.fill.fore_color.rgb = RGBColor.from_string('FFFFFF')
        label(menu,'title',plan.get('closing','感谢各位老师，敬请指正'),box(.04,.046,.71,.115),32*k,font,accent)
        label(menu,'discussion',plan.get('discussion','答辩交流'),box(.045,.235,.91,.109),24*k,font,'173555')
        cols = 1 if len(extra)<3 else 2 if len(extra)<=6 else 3
        rows = (len(extra)+cols-1)//cols
        width = .91/cols
        row_h = min(.53/rows, .19)
        top = .385+(.53-row_h*rows)/2
        menu.notes_slide.notes_text_frame.text = plan.get('closing_notes','谢谢各位老师，欢迎提问。')
        entries.extend([f'## {len(main)+1:02}　{plan.get("discussion","答辩交流")}', '', menu.notes_slide.notes_text_frame.text,
                        '', GUIDE_NAVIGATION, ''])
        for n, (num,caption) in enumerate(extra):
            target = original[num-1]
            x,y = .045+width*(n%cols),top+row_h*(n//cols)
            button = label(menu,f'qa-{n+1}',f'{n+1:02}   {caption}',
                           box(x,y,width-.012,row_h-.022),19*k,font,accent,'EFF4FA',True)
            button.click_action.target_slide = target
            # An existing page label can serve as a compact return link. Otherwise
            # the plan supplies a reserved rectangle in inches.
            slot = plan.get('back_box')
            page = next((o for o in target.shapes if o.name=='page' and o.has_text_frame), None)
            if slot is None:
                if page is None:
                    raise ValueError(f'Slide {num}: reserve a back_box [x,y,w,h] for navigation')
                slot = [page.left/914400,page.top/914400,page.width/914400,page.height/914400]
                if not page.text.isdecimal():
                    raise ValueError(f'Slide {num}: page is not a number, set back_box')
                page.text_frame.clear()
            if (min(slot)<0 or min(slot[2:])<=0 or slot[0]+slot[2]>w+.001 or slot[1]+slot[3]>h+.001):
                raise ValueError('Invalid back_box')
            back = label(target,'back-to-qa',plan.get('back_label','返回'),slot,
                         min(13*k,slot[3]*49,slot[2]*27),font,'FFFFFF',accent,True)
            back.click_action.target_slide = menu
            entries.extend([f'### {n+1:02}　{title(target) or caption}　·　放映文件第 {len(main)+n+2} 页', '', cite(num), '',
                            target.notes_slide.notes_text_frame.text,''])
    if plan.get('title'):
        prs.core_properties.title = plan['title']
    buf = BytesIO()
    prs.save(buf)
    result = Presentation(BytesIO(buf.getvalue()))
    assert_navigation(result,len(main),len(extra))
    dst = Path(output)
    if dst.suffix.lower() != '.pptx':
        raise ValueError('Output must be .pptx')
    if guide and Path(guide).suffix.lower() != '.md':
        raise ValueError('Guide must be .md')
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_bytes(buf.getvalue())
    if guide:
        Path(guide).parent.mkdir(parents=True,exist_ok=True)
        Path(guide).write_text('\n'.join(entries),encoding='utf-8')
    print(f'{len(main)} timed slides ({clock(total)}), {len(extra)} linked backups. Saved {dst}')


def assert_navigation(prs,n,b):
    slides = list(prs.slides)
    if len(slides)!=n+b+bool(b) or any((s._element.get('show')=='0')!=(i>n) for i,s in enumerate(slides)):
        raise ValueError('Unexpected visibility or slide count after saving')
    if not b:
        return
    for j,sl in enumerate(slides[n+1:],1):
        jump = next(x for x in slides[n].shapes if x.name==f'qa-{j}')
        back = next(x for x in sl.shapes if x.name=='back-to-qa')
        if jump.click_action.target_slide != sl or back.click_action.target_slide != slides[n]:
            raise ValueError(f'Broken navigation for backup {j}')


if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('pptx',type=Path)
    ap.add_argument('plan',type=Path)
    ap.add_argument('--output',required=True,type=Path)
    ap.add_argument('--guide',type=Path)
    args=ap.parse_args()
    if args.output.resolve() == args.pptx.resolve() or (args.output.exists() and args.pptx.samefile(args.output)):
        ap.error('Choose an output different from the input deck')
    if args.output.resolve() == args.plan.resolve() or (args.guide and args.guide.resolve() in
            (args.plan.resolve(),args.pptx.resolve(),args.output.resolve())):
        ap.error('Do not overwrite the plan')
    build(Presentation(args.pptx),json.loads(args.plan.read_text(encoding='utf-8-sig')),args.output,args.guide)
