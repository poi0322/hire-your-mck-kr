"""Validate a Korean spec, then write editable Office documents outside the skill."""
import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

import jsonschema
from company_docs import HERE, private_path
from renderer import pptx_render, xlsx_render, tokens


def validate(spec):
    schema = json.loads((HERE / 'docs/spec/storyline.schema.json').read_text(encoding='utf-8'))
    jsonschema.Draft202012Validator(schema).validate(spec)
    if spec['meta'].get('language') != 'ko-KR':
        raise ValueError('meta.language를 ko-KR로 설정하세요.')
    inputs = {i['id']: i for i in spec.get('inputs', [])}
    sources = {s['id']: s for s in spec.get('sources', [])}
    for field in ('inputs', 'data_points', 'slides'):
        items = spec.get(field, [])
        if len({item['id'] for item in items}) != len(items):
            raise ValueError(f'{field} 항목 ID 중복')
    if len(sources) != len(spec.get('sources', [])):
        raise ValueError('중복 출처 ID')
    for source in sources.values():
        if source['kind'] == 'user_provided':
            if source.get('url') or source.get('input_id') not in inputs:
                raise ValueError('내부 출처는 URL 없이 input_id로 연결하세요.')
        elif source.get('url') and not source['url'].startswith(('https://', 'http://')):
            raise ValueError('외부 출처 URL 형식을 확인하세요.')
    for dp in spec.get('data_points', []):
        s = sources[dp['source_id']]
        if s['kind'] == 'user_provided' and inputs[s['input_id']]['kind'] == 'file':
            if not all((dp.get(k) or '').strip() for k in ('locator', 'excerpt')):
                raise ValueError(f"{dp['id']} 내부자료의 근거 위치와 발췌문이 필요합니다.")


def report(spec):
    lines = ['# ' + spec['meta']['title'], '', spec['storyline']['governing_thought'], '', '## 핵심 요약', '']
    lines += ['- ' + item['text'] for item in spec['storyline']['exec_summary']]
    for page, slide in enumerate(spec['slides'], 1):
        if slide['role'] not in ('content', 'backup'):
            continue
        lines.extend(['', f"## {page}. {slide['lead_message']['text']}", '', slide.get('unit_line', '')])
        side = (slide.get('layout') or {}).get('sidebar') or {}
        lines.extend(['', side.get('header', ''), ''])
        lines.extend('- ' + b for b in side.get('bullets', []))
        if slide.get('so_what'):
            lines.extend(['', str(slide['so_what'])])
        for req in slide.get('data_requirements', []):
            if req.get('status') in ('needed', 'not_found'):
                lines.append('- 확인 필요 · ' + req['description'])
    lines.extend(['', '## 근거 자료', ''])
    for s in spec.get('sources', []):
        lines.append('- ' + s['name'] + (' · ' + s['url'] if s.get('url') else ''))
    return '\n'.join(lines) + '\n'


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('spec', type=Path)
    ap.add_argument('--out', required=True, type=private_path)
    ap.add_argument('--pdf', action='store_true', help='LibreOffice로 PDF도 변환')
    ap.add_argument('--replace', action='store_true', help='기존 출력 파일 교체')
    args = ap.parse_args()
    src = args.spec.expanduser().resolve()
    if src != HERE / 'example-kr.json':
        private_path(src)
    spec = json.loads(src.read_text(encoding='utf-8-sig'))
    validate(spec)
    dest = args.out
    name = src.stem
    suffixes = ['.pptx', '-sources.xlsx', '.md'] + (['.pdf'] if args.pdf else [])
    paths = [dest / (name + suffix) for suffix in suffixes]
    if not args.replace and any(p.exists() for p in paths):
        ap.error('동일한 결과물이 있습니다. 새 경로를 사용하거나 --replace를 지정하세요.')
    dest.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=dest) as tmp:
        folder = Path(tmp)
        clean = folder / 'checked.json'
        clean.write_text(json.dumps(spec, ensure_ascii=False), encoding='utf-8')
        subprocess.run([sys.executable, '-X', 'utf8', str(HERE/'tools/spec/check.py'), str(clean)], check=True)
        deck = pptx_render.render(spec, str(folder / paths[0].name))
        for warning in deck['warnings']:
            print('배치 확인 ·', warning, file=sys.stderr)
        xlsx_render.render(spec, str(folder / paths[1].name), tokens.resolve(deck['theme'])['primary'])
        (folder / paths[2].name).write_text(report(spec), encoding='utf-8')
        if args.pdf:
            office = shutil.which('soffice') or '/Applications/LibreOffice.app/Contents/MacOS/soffice'
            if not Path(office).is_file():
                ap.error('PDF 변환에는 LibreOffice가 필요합니다. --pdf를 빼면 기본 파일만 생성합니다.')
            subprocess.run([office, '-env:UserInstallation=' + (folder/'lo').as_uri(), '--headless',
                            '--convert-to', 'pdf', '--outdir', tmp, str(folder / paths[0].name)], check=True)
            if not (folder / paths[3].name).is_file():
                raise ValueError('PDF 변환 실패')
        for path in paths:
            os.replace(folder / path.name, path)
            print(path)


if __name__ == '__main__':
    try:
        main()
    except (ValueError, KeyError, jsonschema.ValidationError, subprocess.CalledProcessError) as exc:
        sys.exit(str(exc))
