# Hire Your McK KR

**사내 자료와 공개 근거로 한국어 전략 보고서를 만드는 Codex 스킬**

> 이번에 출고 인력을 늘려야 할까? 매출원장과 운영 회의록을 검토해서 경영진 보고용으로 만들어 줘. 누락된 지표는 따로 알려 줘.

Codex가 질문을 쟁점으로 나누고 자료를 찾아 결론을 제안합니다. Python은 수치와 계산식을 검수하고 편집 가능한 PowerPoint, 장표별 근거 Excel, Markdown 요약을 만듭니다.

[한국어 스킬 ZIP 다운로드](https://github.com/poi0322/hire-your-mck-kr/raw/refs/heads/main/releases/hire-your-mck-kr.zip) · [예제 PPTX](https://github.com/poi0322/hire-your-mck-kr/raw/refs/heads/main/docs/demo-kr/example-kr.pptx) · [근거 Excel](https://github.com/poi0322/hire-your-mck-kr/raw/refs/heads/main/docs/demo-kr/example-kr-sources.xlsx) · [요약](https://github.com/poi0322/hire-your-mck-kr/blob/main/docs/demo-kr/example-kr.md)

![가상 매출원장을 바탕으로 구성한 보고서 요약](https://raw.githubusercontent.com/poi0322/hire-your-mck-kr/main/docs/demo-kr/overview.svg)

예제에서는 2024년에 온라인 매출이 매장 매출을 추월했습니다. 매출만으로는 출고 인력이 부족한지 판단하기 어려워 주문 건수와 지연율을 다음 확인 항목으로 남겼습니다. 위 그림은 예제 내용을 웹용으로 요약한 것입니다.

## 한국어 보고 문체

기본값은 국내 기업 경영진 보고용 개조식입니다. 제목에는 변화와 시사점을, 본문에는 근거와 조치를 담습니다.

| 구분 | 예제 문구 |
|---|---|
| 장표 제목 | 온라인 매출 비중 확대에 따른 출고 역량 점검 필요 |
| 판단 기준 | 시간대별 주문 건수와 출고 지연율 비교 |
| 결정 사항 | 출고 인력 증원 여부는 주문량과 출고 지연율 확인 후 결정 |

공공기관 보고, 정부 R&D 계획서, IR, 제안서 등은 요청할 때 용도를 알려 주세요. 연구보고서처럼 문장형 설명을 원하면 서술형을 지정할 수 있습니다. Python 출력 시 `--style narrative`는 문체 경고만 끕니다. 기존 문구나 원문 인용을 자동으로 바꾸지 않습니다.

## 설치

Python 3.10 이상과 한글 글꼴이 필요합니다. [Pretendard](https://github.com/orioncactus/pretendard) Regular와 Bold 설치를 권장합니다. 글꼴은 패키지에 포함하지 않습니다.

**ZIP으로 설치**하려면 압축을 풀고 `hire-your-mck-kr` 폴더를 사용자 홈의 `.agents/skills/` 아래에 넣습니다. 최종 위치는 `~/.agents/skills/hire-your-mck-kr/SKILL.md`입니다. 아래 명령에서 Git 복제 단계는 건너뜁니다.

**Git으로 설치**하려면 macOS 또는 Linux에서 다음을 실행합니다.

```sh
SKILL="$HOME/.agents/skills/hire-your-mck-kr"
git clone https://github.com/poi0322/hire-your-mck-kr.git "$SKILL"
cd "$SKILL"
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements-kr.txt
.venv/bin/python mck_kr.py example-kr.json --out "$HOME/mck-demo"
```

Windows PowerShell은 다음과 같습니다.

```powershell
$skill = "$HOME\.agents\skills\hire-your-mck-kr"
git clone https://github.com/poi0322/hire-your-mck-kr.git $skill
Set-Location $skill
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-kr.txt
.\.venv\Scripts\python.exe mck_kr.py example-kr.json --out "$HOME\mck-demo"
```

기본 결과물 세 개가 `mck-demo`에 생성되면 준비가 끝납니다. Codex에서 스킬이 보이지 않으면 새 세션을 열거나 재시작합니다. 한국어판은 최상위 [SKILL.md](SKILL.md)로 실행합니다. 기존 `plugin/`은 원작의 Claude 배포 형식입니다.

## 내 자료로 분석하기

이미 정리된 폴더나 컴퓨터에 마운트한 NAS 경로를 그대로 지정해도 됩니다. 새로 시작하려면 스킬 폴더에서 아래 명령으로 작업 공간을 만듭니다.

```sh
.venv/bin/python company_docs.py init "$HOME/strategy-work"
.venv/bin/python company_docs.py list "$HOME/strategy-work"
.venv/bin/python company_docs.py search "$HOME/strategy-work" "매출" --limit 10
```

초기화하면 회사정보, 제품, 재무, 고객, 전략, 인허가, 회의록, 시장조사, output 폴더가 생깁니다. 자료를 넣은 뒤 **Codex에서 해당 작업 폴더를 열고** 요청하세요.

```text
$hire-your-mck-kr
현재 폴더의 재무 자료와 회의록을 바탕으로 신규 채널 확대 여부를 검토해 줘.
먼저 대표가 판단할 쟁점과 목차를 보여 줘.
실적, 가정, 추정치를 구분하고 수치가 충돌하면 자료별 차이를 알려 줘.
외부 검색은 하지 말고 결과물은 output에 저장해 줘.
```

| 요청 | 분석 방법 |
|---|---|
| “이 원장을 한 장으로 요약해 줘” | 결론 한 문장과 근거 차트, 추가 확인 사항 |
| “목차부터 합의하자” | 장표별 가설과 필요한 자료를 표시한 구성안 |
| “기존 IR을 다시 구성해 줘” | 수치와 결론을 보존하고 원문 오류를 분리 |
| “국내 시장 진입을 검토해 줘” | 공개 통계와 내부 실적을 비교하고 대안과 실패 조건 검토 |
| “제안요청서에 맞춰 작성해 줘” | 요구사항과 수행 근거, 이행 계획 연결 |

## 어떤 자료를 읽을 수 있나요?

| 형식 | 검색 단위와 제약 |
|---|---|
| XLSX | 표시 시트의 행과 마지막으로 저장된 셀 값. 수식은 재계산하지 않음 |
| DOCX · PPTX | 본문·표 또는 슬라이드 텍스트. 그림과 내장 차트의 수치는 별도 대조 |
| PDF · HWPX | PDF 텍스트와 HWPX 본문 요소. 스캔 이미지는 OCR 필요 |
| TXT · MD · CSV · TSV | UTF-8 또는 CP949 텍스트의 행 |

기존 HWP, XLS, DOC, PPT 파일은 지원 형식으로 변환해야 합니다. 검색은 키워드 기반입니다. 검색 결과를 읽은 Codex가 원자료를 대조하고 JSON 명세를 작성합니다. Python 명령만 실행하면 주어진 명세를 검수하고 출력합니다.

### 사내 자료의 취급

- 원본과 작업용 JSON, 산출물은 공개 스킬 폴더 밖에 보관하세요. 스킬의 검색·출력 명령은 스킬 폴더 내부와 그 상위 경로를 거부합니다. 숨김 파일, 하위 심볼릭 링크, output 등은 기본 검색에서 제외합니다.
- 로컬 검색과 기본 렌더링 스크립트는 자료를 업로드하지 않습니다. Codex에 제공한 내용은 해당 실행 환경에서 처리됩니다. 조직의 데이터 정책과 접근 권한을 먼저 확인하세요.
- 공개 웹 출처 재검증은 별도 실행입니다. URL을 검토한 뒤 사용하세요. 내부 원문이나 거래 조건을 검색어에 넣지 않도록 지시합니다. 자동 비식별화 기능은 없습니다.
- Excel에는 발췌문과 근거 위치, PPT에는 편집용 데이터가 들어갈 수 있습니다. 외부 공유 전에는 전체 파일을 검토하세요.

## 출력과 검수

- **한글** · Pretendard, Noto Sans KR, 맑은 고딕, Noto Sans CJK KR, Apple SD Gothic Neo 순으로 설치 글꼴을 확인합니다. `MCK_FONT` 환경변수로 지정할 수 있습니다. 수신 PC에 해당 글꼴이 없으면 줄바꿈이 달라질 수 있습니다.
- **검증** · 제목 두 줄 초과, 근거 누락, 원화 단위 불일치, 계산식 등을 검사합니다. 복합 금액 표기나 서로 다른 기준일의 비교는 원문을 따로 확인하세요. 검사를 통과해도 원자료의 진위나 해석까지 보증하지 않습니다.
- **파일** · 근거 Excel의 계산식 시트에서 입력을 바꾸면 해당 시트가 다시 계산됩니다. PPT와 다른 시트는 명세에서 다시 생성합니다. 기존 결과는 `--replace`를 지정해야 교체됩니다. `--pdf`는 별도 설치된 LibreOffice를 사용합니다.

```sh
.venv/bin/python -m unittest -v test_kr
.venv/bin/python tools/package_kr.py
```

두 번째 명령은 소스 저장소에서만 사용합니다. 배포 목록에 명시된 파일만 `dist/hire-your-mck-kr.zip`에 넣습니다.

## 원작과 라이선스

[Brian Lee의 hire-your-mck](https://github.com/brianlee0113/hire-your-mck)를 포크한 한국어 Codex 버전입니다. 원작의 장표 구성 원칙, 검수기와 렌더링 엔진을 사용합니다. 한국어 스킬, 사내 자료 검색, 원화 검수, 한글 글꼴 처리와 예시를 추가했습니다. McKinsey & Company와 제휴 관계가 없습니다. 지도 경계는 Natural Earth 자료에 기반합니다.

[MIT License](LICENSE) · Copyright (c) 2026 Brian Lee
