"""Local, read-only evidence lookup for an explicitly selected directory."""
import argparse
import json
import os
from pathlib import Path
import re
import sys
import unicodedata
from zipfile import ZipFile

FORMATS = {'.txt', '.md', '.csv', '.tsv', '.xlsx', '.docx', '.pptx', '.pdf', '.hwpx'}
SKIP = {'node_modules', 'venv', 'output', 'outputs', '__pycache__', 'dist'}
FOLDERS = ('00_회사정보', '01_제품', '02_재무', '03_고객', '04_전략', '05_인허가',
           '06_회의록', '07_시장조사', 'output')
HERE = Path(__file__).resolve().parent


def nfc(s):
    return unicodedata.normalize('NFC', str(s))


def private_path(path):
    path = Path(path).expanduser().resolve()
    if path == HERE or HERE in path.parents or path in HERE.parents:
        raise ValueError('공개 스킬 경로와 분리된 작업 폴더를 지정하세요.')
    return path


def documents(root):
    if not root.is_dir():
        raise ValueError('자료 폴더를 찾을 수 없습니다.')
    for folder, dirs, names in os.walk(root, onerror=lambda e: print(e, file=sys.stderr)):
        base = Path(folder)
        dirs[:] = sorted(d for d in dirs if not d.startswith('.') and d.lower() not in SKIP
                         and not (base / d).is_symlink())
        for name in sorted(names):
            p = base / name
            if name.startswith(('.', '~$')) or p.is_symlink() or not p.is_file():
                continue
            if p.suffix.lower() in FORMATS:
                yield p
            elif p.suffix.lower() in {'.hwp', '.xls', '.ppt', '.doc'}:
                print(f'변환 필요: {name}', file=sys.stderr)


def rows(path):
    ext = path.suffix.lower()
    if ext in {'.md', '.txt', '.csv', '.tsv'}:
        try:
            text = path.read_text(encoding='utf-8-sig')
        except UnicodeDecodeError:
            text = path.read_text(encoding='cp949')
        for i, line in enumerate(text.splitlines(), 1):
            yield f'{i}행', line
    elif ext == '.xlsx':
        from openpyxl import load_workbook
        book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
        try:
            for ws in book:
                if ws.sheet_state != 'visible':
                    continue
                for i, row in enumerate(ws.values, 1):
                    yield f'{ws.title}!{i}행', ' | '.join('' if v is None else str(v) for v in row)
        finally:
            book.close()
    elif ext == '.docx':
        from docx import Document
        doc = Document(path)
        for i, para in enumerate(doc.paragraphs, 1):
            yield f'문단 {i}', para.text
        for i, table in enumerate(doc.tables, 1):
            for j, row in enumerate(table.rows, 1):
                yield f'표 {i} · {j}행', ' | '.join(c.text for c in row.cells)
    elif ext == '.pptx':
        from pptx import Presentation
        def shape_text(shapes):
            for shape in shapes:
                if shape.has_text_frame:
                    yield shape.text
                if shape.has_table:
                    for row in shape.table.rows:
                        yield ' | '.join(c.text for c in row.cells)
                if hasattr(shape, 'shapes'):
                    yield from shape_text(shape.shapes)
        for i, slide in enumerate(Presentation(path).slides, 1):
            yield f'슬라이드 {i}', ' '.join(shape_text(slide.shapes))
    elif ext == '.pdf':
        from pypdf import PdfReader
        for i, page in enumerate(PdfReader(path).pages, 1):
            text = page.extract_text()
            if not text.strip():
                print(f'OCR 확인 필요: {path.name} p.{i}', file=sys.stderr)
            yield f'p.{i}', text
    elif ext == '.hwpx':
        from lxml.etree import fromstring, XMLParser
        with ZipFile(path) as z:
            for name in z.namelist():
                if not re.fullmatch(r'Contents/section\d+\.xml', name):
                    continue
                for i, para in enumerate(fromstring(z.read(name), XMLParser(resolve_entities=False, no_network=True)).iter(), 1):
                    if para.tag.endswith('}t') and para.text:
                        yield f'{Path(name).stem} · 요소 {i}', para.text


def search(root, query, limit=20):
    terms = nfc(query).casefold().split()
    if not terms or limit < 1:
        raise ValueError('검색어와 양수인 결과 개수를 지정하세요.')
    found = 0
    for path in documents(root):
        rel = nfc(path.relative_to(root))
        try:
            for loc, value in rows(path):
                text = ' '.join(nfc(value).split())
                hay = text.casefold()
                if not text or not all(word in hay or word in rel.casefold() for word in terms):
                    continue
                start = max(0, min((hay.find(w) for w in terms if w in hay), default=0) - 90)
                yield dict(file=rel, locator=nfc(loc), excerpt=text[start:start + 380])
                found += 1
                if found >= limit:
                    return
        except Exception as exc:
            print(f'읽기 실패: {rel} ({type(exc).__name__})', file=sys.stderr)


def main():
    parser = argparse.ArgumentParser(description='공개 저장소 외부의 자료만 검색합니다.')
    parser.add_argument('action', choices=['init', 'list', 'search'])
    parser.add_argument('folder', type=private_path)
    parser.add_argument('query', nargs='?')
    parser.add_argument('--limit', type=int, default=20)
    args = parser.parse_args()
    root = args.folder
    if args.action == 'init':
        for name in FOLDERS:
            if (root / name).is_symlink():
                parser.error('심볼릭 링크는 초기화하지 않습니다.')
            (root / name).mkdir(parents=True, exist_ok=True)
        print(root)
    elif args.action == 'list':
        for p in documents(root):
            print(nfc(p.relative_to(root)))
    elif args.query:
        for hit in search(root, args.query, args.limit):
            print(json.dumps(hit, ensure_ascii=False))
    else:
        parser.error('검색어를 입력하세요.')


if __name__ == '__main__':
    main()
