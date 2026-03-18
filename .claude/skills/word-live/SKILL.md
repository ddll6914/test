# Word Live 스킬

열린 Word에 실시간으로 콘텐츠를 추가합니다. docx 라이브러리로 렌더링하고, COM으로 Word에 리로드하는 하이브리드 방식입니다.

## 아키텍처

- **렌더링**: docx npm 라이브러리 (report_tool.js와 동일한 코드)
- **표시**: COM(winax)으로 Word에서 문서 닫기 -> 재생성 -> 열기
- **상태**: `data/state.json`에 요소 누적, 매 명령마다 전체 .docx 재생성
- **화면 전환**: `ScreenUpdating = false/true`로 깜빡임 없이 즉시 갱신

## 작업 워크플로우 (필수)

### Step 1: Word 열기
```bash
node .claude/skills/app-launcher/scripts/app_launcher.js open --app word --position left
```

### Step 2: 초기화
```bash
node .claude/skills/word-live/scripts/word_live_tool.js init \
  --json '{"title":"보고서 제목","subtitle":"부제목","date":"2026-03-05","author":"AI Agent"}'
```

### Step 3: 요소 추가 (하나씩 순서대로)
각 명령 실행 시 Word 문서가 즉시 갱신됩니다.

### Step 4: 저장
```bash
node .claude/skills/word-live/scripts/word_live_tool.js save "output/report.docx"
```

## CLI 명령어

```bash
TOOL=".claude/skills/word-live/scripts/word_live_tool.js"

# 초기화 (표지 생성)
node $TOOL init --json '{"title":"..","subtitle":"..","date":"..","author":".."}'

# 섹션 제목 (번호 + 밑줄)
node $TOOL add-heading "제목 텍스트" --num 1

# 본문 텍스트 (**볼드** 지원, \n 줄바꿈)
node $TOOL add-text "본문 텍스트"

# KPI 카드 (가로 배치)
node $TOOL add-kpi --json '[{"label":"지표명","value":"값","sub":"보조텍스트"}]'

# 강조 박스 (왼쪽 파란 바 + 배경)
node $TOOL add-callout "강조 텍스트" --label "KEY INSIGHT"

# 테이블
node $TOOL add-table --json '{"headers":["A","B","C"],"rows":[["1","2","3"],["4","5","6"]]}'

# 글머리 기호 목록
node $TOOL add-bullets --json '["항목1","항목2","항목3"]'

# 이미지
node $TOOL add-image "output/chart.png" --width 550 --height 340 --caption "그림 설명"

# 구분선
node $TOOL add-separator

# 헤더/푸터 변경
node $TOOL set-header-footer --json '{"header":"보고서명","footer":"Confidential"}'

# 저장
node $TOOL save "output/report.docx"

# PDF 저장 (Word COM 활용)
node $TOOL save-pdf "output/report.pdf"
```

## 부분 실행 규칙 (CRITICAL)

- **한 번에 하나의 명령만 실행** (전체를 한 번에 넣지 말 것)
- 매 명령마다 state.json 갱신 -> .docx 재생성 -> Word 리로드
- 이전 명령 결과를 확인하면서 다음 명령 진행

```
[1] node $TOOL init --json '...'
[2] node $TOOL add-heading "개요" --num 1
[3] node $TOOL add-text "본문..."
[4] node $TOOL add-kpi --json '[...]'
[5] ... 반복
```

## 디자인 시스템

report_tool.js와 **100% 동일**한 디자인:

| 요소 | 폰트 | 크기 | 색상 |
|------|------|------|------|
| 제목 | Calibri Bold | 28pt | #111827 |
| 섹션 번호 | Calibri Bold | 14pt | #2563EB (primary) |
| 본문 | Calibri | 10.5pt | #374151 |
| KPI 값 | Calibri Bold | 16pt | #2563EB |
| KPI 라벨 | Calibri | 9pt | #6B7280 |
| Callout | Calibri | 10.5pt | #1D4ED8 |
| Disclaimer | Calibri Italic | 8pt | #9CA3AF |

## 상태 JSON 구조

`data/state.json`:
```json
{
  "title": "보고서 제목",
  "subtitle": "부제목",
  "date": "2026-03-05",
  "author": "AI Agent",
  "headerText": "",
  "footerText": "",
  "elements": [
    {"type": "heading", "text": "...", "num": 1},
    {"type": "text", "text": "..."},
    {"type": "kpi", "kpis": [{"label":"..","value":"..","sub":".."}]},
    {"type": "callout", "text": "...", "label": "KEY INSIGHT"},
    {"type": "table", "headers": [...], "rows": [[...]]},
    {"type": "bullets", "items": [...]},
    {"type": "image", "path": "...", "caption": "...", "width": 550, "height": 340},
    {"type": "separator"}
  ]
}
```

## --no-preview 모드 (생성 후 열기)

Word 실시간 미리보기 없이 .docx 파일만 생성하는 모드입니다.
모든 명령에 `--no-preview` 플래그를 붙이면 Word를 열지 않고 문서를 구성합니다.
완성 후 `save`로 저장하고, `start "" "output/파일.docx"`로 Word에서 열어 보여줍니다.

```bash
node $TOOL init --no-preview --json '{"title":"보고서",...}'
node $TOOL add-heading --no-preview "개요" --num 1
node $TOOL add-text --no-preview "본문..."
node $TOOL save "output/report.docx"
start "" "output/report.docx"
```

## 주의사항

- 실시간 모드: app-launcher로 Word를 먼저 열어야 함 (**반드시 --position left**)
- --no-preview 모드: Word 없이 진행, save 후 start로 열기
- 명령은 반드시 하나씩 순서대로 실행
- 보고서는 반드시 한글로 작성
- 숫자는 세 자리마다 쉼표(,) 사용
- chart_tool.js로 차트 이미지를 먼저 생성한 후 add-image로 삽입
- Node.js + docx + winax 필요 (루트 package.json에서 npm install)
