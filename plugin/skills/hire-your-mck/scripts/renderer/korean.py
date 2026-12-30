"""Korean text metrics and Office language settings. Do not bundle font files."""
import os
from pathlib import Path
from . import measure, tokens

FAMILIES = {
    'Pretendard': ('Pretendard-Regular.otf', 'Pretendard-Bold.otf'),
    'Noto Sans KR': ('NotoSansKR-Regular.otf', 'NotoSansKR-Bold.otf'),
    'Malgun Gothic': ('malgun.ttf', 'malgunbd.ttf'),
    'Noto Sans CJK KR': ('NotoSansCJK-Regular.ttc', 'NotoSansCJK-Bold.ttc'),
    'Apple SD Gothic Neo': ('AppleSDGothicNeo.ttc', 'AppleSDGothicNeo.ttc'),
}


def font():
    extra = [Path.home()/'.local/share/fonts', Path.home()/'AppData/Local/Microsoft/Windows/Fonts']
    for path in extra:
        if str(path) not in measure._DIRS:
            measure._DIRS.append(str(path))
    preferred = os.getenv('MCK_FONT')
    if preferred and preferred not in FAMILIES:
        raise ValueError('MCK_FONT 지원 범위: ' + ', '.join(FAMILIES))
    for family in ([preferred] if preferred else FAMILIES):
        files = FAMILIES[family]
        candidates = [[f, f.replace('.otf', '.ttf')] for f in files]
        if family == 'Noto Sans KR':
            for names in candidates:
                names.extend(['NotoSansKR-VariableFont_wght.ttf', 'NotoSansKR[wght].ttf'])
        measure._FILES[family.lower()] = candidates
        if all(measure._font(family, bold) for bold in (False, True)):
            return family
    raise ValueError('한글 글꼴을 찾지 못했습니다. Pretendard 기본·굵은 글꼴을 설치하세요.')


def title_lines(text):
    return measure.lines(text, tokens.GRID['title_w'], font(), tokens.SIZES['title'], True)


def office_fonts(prs, family):
    from pptx.oxml.ns import qn
    from lxml import etree
    for slide in prs.slides:
        parts = [slide._element]
        parts.extend(sh.chart._element for sh in slide.shapes if sh.has_chart)
        for root in parts:
            for pr in root.iter(qn('a:rPr'), qn('a:defRPr'), qn('a:endParaRPr')):
                pr.set('lang', 'ko-KR')
                ea = pr.find(qn('a:ea'))
                if ea is None:
                    ea = etree.Element(qn('a:ea'))
                    latin = pr.find(qn('a:latin'))
                    if latin is not None:
                        latin.addnext(ea)
                    else:
                        pr.append(ea)
                ea.set('typeface', family)


def workbook(wb):
    """Localize labels only. Names and evidence quoted from documents are immutable."""
    from copy import copy
    from openpyxl.styles import Alignment
    family = font()
    heads = {
        'Index': ('장표 목록', 1, '쪽|제목|상태|근거 수치|미확인|시트'),
        'Sources': ('출처', 1, 'ID|자료명|유형|등급|발행처|URL|발행일|확인일|원출처|유효한 이유'),
        'Calculations': ('계산식', 4, 'ID|항목|값|단위|기간|구분|계산 근거|가정|출처|하한|상한|범위 근거'),
    }
    types = {'user_provided': '제공 자료', 'web': '공개 자료', 'derived': '계산',
             'calculated': '계산', 'estimate': '추정', 'input': '입력', 'needed': '필요'}
    statuses = {'filled': '작성', 'ghost': '구성안', 'qa_passed': '검수 완료', 'drafted': '초안'}
    grades = {'A': '원문 재확인 및 핵심 수치 교차 검증', 'B': '제공 자료 또는 추가 교차 검증 필요',
              'C': '출처 신뢰도, 원문 접근 또는 자료 간 불일치 확인 필요', 'E': '가정을 포함한 추정치'}
    for ws in wb:
        key = ws.title
        title, idx, labels = heads.get(key, (key, 4,
            '지표|값|단위|기간|자료명|출처 유형|등급|검증|URL|원문 발췌|근거 위치|확인일|사용 위치|계산 근거|검증 내역'))
        ws.title = title
        if key == 'Index':
            for row in ws.iter_rows(min_row=2):
                a, b, status = row[:3]
                if a.value in grades:
                    b.value = grades[a.value]
                elif a.value is None and b.value:
                    b.value = '수치별 검증 등급 안내'
                elif status.value:
                    status.value = statuses.get(status.value, status.value)
                    b.alignment = Alignment(wrap_text=True, vertical='center')
                    ws.row_dimensions[b.row].height = 38
            ws.freeze_panes = 'B2'
        elif key == 'Calculations':
            ws['A1'] = '추정과 계산 근거'
            ws['A2'] = '파란색 입력값을 바꾸면 이 시트의 수식 결과가 갱신됩니다.'
        elif key == 'Sources':
            ws.freeze_panes = 'B2'
        else:
            ws['A2'] = ws['A2'].value.replace('Status:', '상태').replace('archetype:', '장표 유형')
            for a, b in statuses.items():
                ws['A2'] = ws['A2'].value.replace(a, b)
        for col, label in enumerate(labels.split('|'), 1):
            cell = ws.cell(idx, col, label)
            dim = ws.column_dimensions[cell.column_letter]
            dim.width = max(dim.width, 14 if col > 1 else 10)
        ws.row_dimensions[idx].height = 23
        for cells in ws.iter_rows():
            r = cells[0].row
            if r > idx and key != 'Index':
                kind = cells[2 if key == 'Sources' else 5]
                kind.value = types.get(kind.value, kind.value)
                if key not in heads:
                    if cells[1].value == 'MISSING':
                        cells[1].value = '미확인'
                    if cells[13].value:
                        cells[13].value = cells[13].value.replace('live formula: Calculations!', '수식 · 계산식!').replace('(from ', '(입력 ')
                    if cells[14].value:
                        cells[14].value = cells[14].value.replace('derived; weakest input:', '계산 · 최저 등급 근거').replace('user data', '제공 자료').replace('not re-checked','재확인 필요').replace('re-checked', '재확인').replace('estimate', '추정')
            for cell in cells:
                if cell.value is None:
                    continue
                # A quoted string starting with "=" must never become a formula.
                if cell.data_type == 'f' and not (key == 'Calculations' and r > 4 and cell.column == 3):
                    cell.data_type = 's'
                style = copy(cell.font)
                style.name = family
                cell.font = style
