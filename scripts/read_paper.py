"""Read local manuscript text with stable, human-readable source locations."""
import argparse
from pathlib import Path
import re
from zipfile import ZipFile
from xml.etree import ElementTree as ET


def paragraphs(path):
    path = Path(path)
    ext = path.suffix.lower()
    if ext in {'.md', '.markdown', '.txt'}:
        for i, text in enumerate(path.read_text(encoding='utf-8-sig').splitlines(), 1):
            if text.strip():
                yield f'L{i}', text.strip()
    elif ext == '.docx':
        w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        with ZipFile(path) as z:
            body = ET.fromstring(z.read('word/document.xml')).find(w+'body')
        for i, p in enumerate(body.iter(w+'p'), 1):
            text = ''.join(t.text or '' for t in p.iter(w+'t')).strip()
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
    args = parser.parse_args()
    doc = read(args.paper)
    missing = set(args.at or []) - doc.keys()
    if missing:
        parser.error('Unknown locations: ' + ', '.join(sorted(missing)))
    for key in args.at or doc:
        if not args.find or re.search(args.find, doc[key], re.I):
            print(f'[{key}] {doc[key]}')
