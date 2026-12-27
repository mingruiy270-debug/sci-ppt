"""Read local manuscript text with stable, human-readable source locations."""
import argparse
from pathlib import Path
import re
from zipfile import ZipFile
from xml.etree import ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'


def _word_text(node):
    """Retain common Office Math structures and visible separators in reading order."""
    if node is None:
        return ''
    tag = node.tag
    if tag in (W+'t', M+'t'):
        return node.text or ''
    if tag in (W+'del', W+'moveFrom', W+'txbxContent'):
        return ''
    if tag in (W+'br', W+'cr', W+'tab'):
        return ' '
    if tag in (M+'sSup', M+'sSub', M+'sSubSup'):
        base = _word_text(node.find(M+'e'))
        for name,op in (('sub','_'),('sup','^')):
            token = _word_text(node.find(M+name))
            if token:
                base += op+'('+token+')'
        return base
    if tag == M+'f':
        return '({})/({})'.format(_word_text(node.find(M+'num')), _word_text(node.find(M+'den')))
    value = ''.join(_word_text(child) for child in node)
    if tag == M+'oMath' and any(n.tag.startswith(M) and n.tag[len(M):] in
            ('rad','nary','m','func','d','limLow','limUpp','eqArr','acc','bar') for n in node.iter()):
        return f'[check equation in original: {value}]'
    return value


def figure_context(doc, number):
    """Find figure callouts and split legends. Return source locations, not inferred claims."""
    number = str(number).strip()
    if not re.fullmatch(r'[Ss]?\d+',number):
        raise ValueError('Use a figure number such as 2 or S2')
    pattern = re.compile(r'(?:\bfig(?:ure)?s?\.?\s*|图\s*)'+re.escape(number)+r'(?!\d)',re.I)
    keys = list(doc)
    chosen = set()
    for i,key in enumerate(keys):
        value = doc[key]
        if not pattern.search(value):
            continue
        chosen.add(key)
        if pattern.match(value.lstrip('#* ')) and i+1<len(keys):
            nxt = keys[i+1]
            if re.match(r'^\s*\**(?:\([A-Za-z]\)|[a-zA-Z]\b)',doc[nxt]):
                chosen.add(nxt)
    return [k for k in keys if k in chosen]


def check_anchors(doc, anchors, checks=None):
    """Check that a literal from a versioned source still appears at a cited location."""
    if not isinstance(anchors,list) or any(not isinstance(k,str) or k not in doc for k in anchors):
        raise ValueError(f'Unknown manuscript anchors: {anchors}')
    if checks is not None and not isinstance(checks,dict):
        raise ValueError('anchor_checks must map locations to verbatim excerpts')
    for key, phrase in (checks or {}).items():
        if not isinstance(phrase,str) or not phrase.strip() or key not in anchors:
            raise ValueError(f'Check the source text at {key} before reusing this slide')
        snippet = ' '.join(phrase.split())
        pattern = re.escape(snippet)
        if snippet[0].isdigit():
            pattern = r'(?<!\d)(?<!\d\.)' + pattern
        if snippet[-1].isdigit():
            pattern += r'(?!\d|\.\d)'
        if not re.search(pattern,' '.join(doc[key].split())):
            raise ValueError(f'Check the source text at {key} before reusing this slide')


def table_rows(path, sheet, header_row=1):
    """Yield Excel row numbers and named values. Read only the specified worksheet."""
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise ValueError('Excel source tables require optional openpyxl') from exc
    if type(header_row) is not int or header_row<1:
        raise ValueError('header_row starts at 1')
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        rows = book[sheet].iter_rows(min_row=header_row, values_only=True)
        keys = [str(k).strip() if k is not None else '' for k in next(rows, ())]
        while keys and not keys[-1]:
            keys.pop()
        if not keys or '' in keys or len(set(keys))!=len(keys):
            raise ValueError(f'{sheet}: choose a row with unique, non-empty headers')
        for idx,values in enumerate(rows,header_row+1):
            if any(v is not None for v in values[len(keys):]):
                raise ValueError(f'{sheet} row {idx} has data beyond named columns')
            if any(v is not None for v in values):
                yield idx,dict(zip(keys,values))
    finally:
        book.close()


def paragraphs(path):
    path = Path(path)
    ext = path.suffix.lower()
    if ext in {'.md', '.markdown', '.txt'}:
        for i, text in enumerate(path.read_text(encoding='utf-8-sig').splitlines(), 1):
            if text.strip():
                yield f'L{i}', text.strip()
    elif ext == '.docx':
        with ZipFile(path) as z:
            body = ET.fromstring(z.read('word/document.xml')).find(W+'body')
        for i, p in enumerate(body.iter(W+'p'), 1):
            text = _word_text(p).strip()
            if text:
                yield f'P{i}', text
    elif ext == '.pdf':
        try:
            import pymupdf
        except ImportError as exc:
            raise ValueError('PDF text requires PyMuPDF. Markdown and DOCX need no extra package.') from exc
        with pymupdf.open(path) as doc:
            for i, page in enumerate(doc, 1):
                # Do not silently skip scans. Preserve the physical PDF page number.
                text = page.get_text('text', sort=True).strip()
                if text:
                    yield f'p{i}', text
                else:
                    import sys
                    print(f'{path.name} p{i}: no selectable text, inspect the page visually', file=sys.stderr)
    else:
        raise ValueError('Supported manuscript formats: MD, TXT, DOCX, PDF')


def read(path):
    result = dict(paragraphs(path))
    if not result:
        raise ValueError(f'{path}: no readable text. Inspect the original or obtain OCR.')
    return result


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('paper', type=Path)
    parser.add_argument('--find', help='Case-insensitive regular expression matched per paragraph, line or PDF page')
    parser.add_argument('--at', nargs='+', help='Print only specified locations')
    parser.add_argument('--figure', help='Find explicit callouts and legends, e.g. 3 or S3')
    parser.add_argument('--sheet', help='XLSX worksheet to preview instead of reading a manuscript')
    parser.add_argument('--header-row',type=int,default=1)
    parser.add_argument('--limit',type=int,default=10,help='Maximum spreadsheet rows to preview')
    args = parser.parse_args()
    if args.sheet:
        from itertools import islice
        if args.figure or args.at or args.find or args.limit<1:
            parser.error('Use --sheet with --header-row and a positive --limit only')
        for row, values in islice(table_rows(args.paper,args.sheet,args.header_row),args.limit):
            print(f'[{args.sheet}!{row}] {values}')
        raise SystemExit(0)
    doc = read(args.paper)
    missing = set(args.at or []) - doc.keys()
    if missing:
        parser.error('Unknown locations: ' + ', '.join(sorted(missing)))
    keys = figure_context(doc,args.figure) if args.figure else doc
    for key in args.at or keys:
        if key not in keys:
            continue
        if not args.find or re.search(args.find, doc[key], re.I):
            print(f'[{key}] {doc[key]}')
