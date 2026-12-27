"""Allocate an evidence area by figure aspect ratio and caption length."""
from math import ceil
from unicodedata import east_asian_width
from PIL import Image, ImageChops


def margins_for(pic, item):
    """Convert a manually reviewed source window to reversible PowerPoint crops."""
    if 'panel' not in item:
        return white_margins(pic) if item.get('trim_white') else (0,0,0,0)
    if item.get('trim_white'):
        raise ValueError('Use panel or trim_white, not both')
    if getattr(pic,'is_animated',False) or pic.getexif().get(274,1)!=1:
        raise ValueError('Select an upright, single-frame source for panel display')
    p = item['panel']
    if not isinstance(p,(tuple,list)) or len(p)!=4 or not all(type(v) in (int,float) for v in p):
        raise ValueError('panel must be [left, top, right, bottom] as fractions')
    l,t,r,b = p
    if not (0<=l<r<=1 and 0<=t<b<=1 and (r-l)*pic.width>=1 and (b-t)*pic.height>=1):
        raise ValueError('panel outside source or smaller than a pixel')
    return l,t,1-r,1-b


def white_margins(pic, pad=.015):
    """Measure only contiguous, entirely white/transparent edges for native PPT cropping."""
    if getattr(pic,'is_animated',False) or pic.getexif().get(274,1)!=1:
        return (0,0,0,0)
    bg = Image.new('RGBA',pic.size,'white')
    visible = Image.alpha_composite(bg,pic.convert('RGBA')).convert('RGB')
    bounds = ImageChops.difference(visible,bg.convert('RGB')).getbbox()
    if not bounds:
        raise ValueError('Blank figure')
    l,t,r,b = bounds
    return tuple(max(0, min(.28, v-pad)) for v in
                 (l/pic.width,t/pic.height,1-r/pic.width,1-b/pic.height))


def aspect(pic, margins):
    l,t,r,b = margins
    return pic.width*(1-l-r)/(pic.height*(1-t-b))


def fit(ratio, box):
    x, y, w, h = box
    pw = min(w, h * ratio)
    ph = pw / ratio
    return [x + (w-pw)/2, y + (h-ph)/2, pw, ph]


def arrangements(ratios, box, gap=.16):
    """Generate alternatives in reading order. Never reorder/hide figures."""
    x, y, w, h = box
    n = len(ratios)
    if n == 1:
        yield [fit(ratios[0], box)]
        return
    for stacked in (False, True):
        along = h if stacked else w
        available = along - (n-1)*gap
        weights = [1/r if stacked else r for r in ratios]
        for mix in (0, .5, 1):
            cursor, boxes = 0, []
            for r, weight in zip(ratios, weights):
                length = available * (mix*weight/sum(weights)+(1-mix)/n)
                region = [x, y+cursor, w, length] if stacked else [x+cursor, y, length, h]
                boxes.append(fit(r, region))
                cursor += length+gap
            yield boxes
    if n == 3:
        for split in (.42, .53, .64):
            left = (w-gap)*split
            right = [x+left+gap, y, w-left-gap, h]
            for pair in arrangements(ratios[1:], right, gap):
                yield [fit(ratios[0], [x, y, left, h])] + pair


def score(boxes):
    areas = [w*h for _, _, w, h in boxes]
    return .65*sum(areas) + .35*len(areas)*min(areas)


def units(s):
    return sum(1 if east_asian_width(c) in ('F', 'W') else .57 for c in s)


def lines(value, width, pts):
    # Conservative estimate only. The final render is authoritative.
    return sum(max(1, ceil(units(t)*pts/(68*width))) for t in value.split('\n'))


def balance(value, width, pts):
    """Balance a short two-line Chinese explanation. Keep Latin words intact."""
    cap = width*68/pts
    if '\n' in value or not cap<units(value)<=cap*1.9:
        return value
    candidates=[]
    for i in range(1,len(value)):
        if value[i] in '。；，、：！？）”》' or value[i-1] in '（“《':
            continue
        if not any('\u4e00'<=c<='\u9fff' for c in value[i-1:i+1]):
            continue
        left,right = units(value[:i]),units(value[i:])
        if max(left,right)<=cap and min(left,right)>=4:
            candidates.append((abs(left-right)-(5 if value[i-1] in '，。；' else 0),i))
    if not candidates:
        return value
    i=min(candidates)[1]
    return value[:i].rstrip()+'\n'+value[i:].lstrip()


def compose(page, parent, sw, sh, theme):
    images = page.get('images', [])
    notes = page.get('insights', [])
    if page['layout'] not in ('auto','side','bottom'):
        raise ValueError('Unknown evidence layout')
    if not isinstance(notes,list):
        raise ValueError('insights must be a list')
    headings = [t.get('heading','') if isinstance(t,dict) else '' for t in notes]
    notes = [t.get('body') if isinstance(t,dict) else t for t in notes]
    if any(not isinstance(t,str) or not t.strip() for t in notes) or any(not isinstance(t,str) for t in headings):
        raise ValueError('Each insight needs a short body and optionally a heading')
    if not 1 <= len(images) <= 3 or len(notes) > 3:
        raise ValueError('Use 1–3 images and up to 3 insights, or split the evidence across slides')
    if (page.get('shapes') or page.get('texts') or page.get('title_box')
            or any('box' in im for im in images)):
        raise ValueError('For manual coordinates omit layout and insights')
    ratios, crops = [], []
    for im in images:
        with Image.open(parent/im['path']) as pic:
            margins = margins_for(pic,im)
            crops.append(margins)
            ratios.append(aspect(pic,margins))
    scale = min(1, sw/(40/3), sh/7.5)
    x, y, w = .035*sw, .203*sh, .93*sw
    h = (.858 if page.get('takeaway') else .927)*sh-y
    gap = .17*scale
    size = page.get('body_size', 20*scale)
    if size <= 0:
        raise ValueError('body_size must be positive')
    def heading_height(t,tw):
        return (lines(t,tw-.32,size)*1.3*size/72+.03) if t else 0
    def block_height(i,tw):
        return lines(notes[i],tw-.32,size)*1.32*size/72 + heading_height(headings[i],tw)+.20
    choices = []
    layouts = ['side', 'bottom'] if page['layout']=='auto' else [page['layout']]
    for layout in layouts if notes else ['full']:
        if layout=='side':
            for frac in (.45, .40, .35, .30):
                tw = w*frac
                heights = [block_height(i,tw) for i in range(len(notes))]
                if sum(heights)+(len(notes)-1)*gap > h:
                    continue
                slots = []
                spare = (h-sum(heights)-(len(notes)-1)*gap)/len(notes)
                extra = min(spare,.62*scale)
                top = y + (spare-extra)*len(notes)/2
                for height in heights:
                    slots.append([x+w-tw, top, tw, height+extra])
                    top += height+extra+gap
                choices.append(([x, y, w-tw-gap, h], slots))
        elif layout=='bottom':
            tw = (w-gap*(len(notes)-1))/len(notes)
            th = max(block_height(i,tw) for i in range(len(notes)))
            if th < .43*h:
                slots = [[x+i*(tw+gap), y+h-th, tw, th] for i in range(len(notes))]
                choices.append(([x, y, w, h-th-gap], slots))
        elif layout=='full' and not notes:
            choices.append(([x,y,w,h], []))
        else:
            raise ValueError('layout must be auto, side or bottom')
    if not choices:
        raise ValueError('Insights do not fit. Shorten them, move supporting text to notes or split this slide.')
    # Reward large readable figures, using occupied caption area as a tiebreaker.
    options = ((figs, slots) for region, slots in choices for figs in arrangements(ratios, region, gap))
    boxes, slots = max(options, key=lambda p: score(p[0]) + .10*sum(b[2]*b[3] for b in p[1]))
    if any(min(b[2:]) < .68*scale for b in boxes):
        raise ValueError('A figure would be too small. Split the page or use a manual layout.')
    out = dict(page, images=[dict(im, box=b, _crop=c) for im,b,c in zip(images,boxes,crops)], shapes=[], texts=[])
    for i, (value, (bx,by,bw,bh)) in enumerate(zip(notes,slots),1):
        out['shapes'].extend([
            dict(box=[bx,by,bw,bh], fill=theme.get('insight_fill','F2F6F8')),
            dict(box=[bx,by,.04*scale,bh], fill=theme['accent'])])
        header = headings[i-1]
        hh = heading_height(header,bw)
        if header:
            top = by + .07 + (bh-block_height(i-1,bw))*.5
            out['texts'].append(dict(text=header,box=[bx+.17,top,bw-.29,hh],size=size,
                                     bold=True,color=theme['accent'],id=f'insight-heading-{i}'))
            by,bh = top+hh,block_height(i-1,bw)-hh-.09
        out['texts'].append(dict(text=balance(value,bw-.32,size), box=[bx+.17,by+.03,bw-.29,bh-.06],
                                 size=size, middle=True, id=f'insight-{i}'))
    return out
