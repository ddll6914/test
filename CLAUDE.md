# AI 비서 라이브 데모 - 시연(Siyeon)

이 프로젝트는 AI 에이전트가 실제로 Office, Gmail, 웹페이지를 자동 조작하는 데모 시스템입니다.
영업사원이 수강 상담 시 사용할 수 있도록 **3가지 모드**로 동작합니다.

---

## 모드 라우팅

| 키워드 | 모드 | 동작 |
|--------|------|------|
| **셋업 모드** | 초기 설정 | npm install + Gmail 로그인 + 보조이메일 저장 |
| **가이드 모드** | 안내 | `guide.md`를 Read하고, 비개발자 대상으로 데모 시스템 설명 |
| **데모 모드** | 시연 | `demo.md`를 Read하고, demo1~demo5 시연 실행 대기 |

### 모드 진입 규칙
- 위 키워드가 입력되면 해당 모드의 md 파일을 **즉시 Read**하여 지시를 따른다
- 모드 키워드 없이 `demo1`~`demo5`가 입력되면 자동으로 데모 모드 진입
- 모드 키워드 없이 일반 질문이면 자동으로 가이드 모드 진입

---

## 셋업 모드 (초기 환경 설정)

새 환경에서 처음 사용할 때, "셋업 모드"라고 입력하면 아래 순서대로 진행합니다.

### Step 0: 초기화 (기존 산출물 정리)
```bash
# output 폴더 비우기 (이전 데모 산출물 제거)
rm -rf output/*
# 열려 있는 Office 앱 모두 종료
node .claude/skills/app-launcher/scripts/app_launcher.js close --app excel
node .claude/skills/app-launcher/scripts/app_launcher.js close --app word
node .claude/skills/app-launcher/scripts/app_launcher.js close --app powerpoint
```

### Step 1: 의존성 설치
```bash
cd {프로젝트 루트}
npm install
```

### Step 2: Gmail 로그인 셋업
```bash
node .claude/skills/gmail/scripts/gmail-cli.js --setup
```
Chrome이 열리면 사용자가 Google 계정으로 직접 로그인한 뒤 브라우저를 닫습니다.
로그인 세션이 `.claude/skills/gmail/chrome_profile/`에 저장됩니다.

### Step 3: 보조이메일 저장
사용자에게 **보조이메일 주소**를 물어봅니다:
> "데모에서 이메일 발송 시 기본 수신자로 사용할 이메일 주소를 알려주세요."

입력받은 이메일을 `config.json`에 저장합니다:
```json
{
  "auxiliary_email": "사용자가 입력한 이메일"
}
```
이 이메일은 demo4(Gmail 발송)에서 `--to`를 명시하지 않았을 때 기본 수신자로 사용됩니다.

### Step 4: 동작 확인
```bash
# Office 앱 테스트
node .claude/skills/app-launcher/scripts/app_launcher.js open --app excel --position left
# Excel 연결 테스트
node .claude/skills/excel-live/scripts/excel_live_tool.js connect
```
정상 작동하면 셋업 완료를 안내합니다.

### 사전 요구사항
- **Node.js** v18 이상
- **Microsoft Office** (Excel, Word, PowerPoint) - 데스크톱 버전
- **Google Chrome** - Gmail 자동화에 필요
- **Windows** 전용

---

## config.json

프로젝트 루트의 `config.json`에 환경별 설정을 저장합니다.

| 키 | 용도 | 기본값 |
|----|------|--------|
| `auxiliary_email` | demo4 기본 수신 이메일 | (셋업 시 저장) |

demo4에서 `--to` 없이 이메일 발송 요청이 오면, config.json의 `auxiliary_email`을 사용합니다.
config.json이 없거나 `auxiliary_email`이 비어있으면 사용자에게 수신자를 물어봅니다.

---

## 스킬 (도구) 목록

모든 도구는 `.claude/skills/` 폴더에 스킬로 등록되어 있습니다:

| 스킬 | 용도 |
|------|------|
| app-launcher | 앱 실행 + 화면 위치 지정 |
| excel-live | 열린 Excel 실시간 제어 |
| word-live | 열린 Word 실시간 문서 생성 |
| ppt-live | PPT 직접 요소 배치 |
| chart | 차트 이미지 생성 (bar/pie/line) |
| gmail | Gmail 발송 |
| web-live | 웹페이지 실시간 생성 (Huemint 팔레트 + 단일 HTML) |

## 중요 규칙

- 모든 스킬은 Node.js 기반 (루트에서 `npm install` 필수)
- Office 앱은 반드시 `app-launcher`로 먼저 열고 난 뒤 live 스킬 실행
- **Office 앱은 저장 후 닫지 않고 띄워둔다** (Excel, Word, PowerPoint 모두)
- **Excel 합계행은 반드시 `--formula` 플래그로 SUM 등 수식 사용** (하드코딩 금지)
- **Word save-pdf는 사용하지 않는다**
- **PPT는 CLI 도구 대신 `node -e`로 COM API 직접 호출** (SKILL.md 참조)
  - 960x540 캔버스에서 HTML처럼 좌표/크기 계산하여 요소 배치
  - Excel/Word는 기존 CLI 도구 사용 OK (셀/문서흐름 기반)
- **winax 컬렉션 접근 시 `.Item()` 필수** (예: `Slides.Item(1)`, `Borders.Item(-3)`)
- gmail 서버는 `--open` 후 약 15초 대기 필요
- 사용자에게 확인을 묻지 않고 즉시 실행
- 한국어로 응답

---

## 스킬 CLI 빠른 참조

### excel-live CLI
```bash
node .claude/skills/excel-live/scripts/excel_live_tool.js connect
node ... write-cell A1 "Value"
node ... write-cell B20 "=SUM(B5:B19)" --formula
node ... write-rows --json '[{"Product":"X","Qty":10}]' --start A1 --delay 300 --highlight --headers
node ... format "A1:D1" --bg 2563EB --bold --font-color FFFFFF --align center
node ... format "C2:C16" --number-format "#,##0"
node ... format "A2:D16" --border --valign center
node ... format "A:A" --col-width 22
node ... format "A18:D18" --merge --bold --align center
node ... save "output/sales_report.xlsx"
```

### word-live CLI (--no-preview 플래그 사용 = demo2 방식)
```bash
node .claude/skills/word-live/scripts/word_live_tool.js init --no-preview \
  --json '{"title":"보고서","subtitle":"부제","date":"2026-03-17","author":"AI Agent"}'
node ... add-heading --no-preview "개요" --num 1
node ... add-text --no-preview "본문 내용"
node ... add-kpi --no-preview --json '[{"label":"총 매출","value":"₩1,234M","sub":"2026"}]'
node ... add-callout --no-preview "핵심 인사이트" --label "KEY INSIGHT"
node ... add-table --no-preview --json '{"headers":["A","B"],"rows":[["1","2"]]}'
node ... add-bullets --no-preview --json '["항목1","항목2"]'
node ... add-image --no-preview "output/chart.png" --width 550 --height 340 --caption "차트"
node ... save "output/sales_report.docx"
# 저장 후 열기
start "" "output/sales_report.docx"
```

### chart CLI
```bash
node .claude/skills/chart/scripts/chart_tool.js \
  --bar --data '[{"label":"A","value":100}]' --title "매출" --output output/chart.png
# --pie, --line 동일 패턴
```

### gmail CLI (순서 엄수)
```bash
# 1) 백그라운드 실행 후 15초 대기 (run_in_background 필수)
node .claude/skills/gmail/scripts/gmail-cli.js --open
# 2) 연결 확인
node .claude/skills/gmail/scripts/gmail-cli.js --test
# 3) 발송
node .claude/skills/gmail/scripts/gmail-cli.js --send \
  --to "user@example.com" --subject "제목" --body "본문"
# 4) 종료
node .claude/skills/gmail/scripts/gmail-cli.js --close
```

### PPT (node -e 패턴)
```javascript
node -e "
var winax = require('winax');
var ppt = new winax.Object('PowerPoint.Application', {activate:true});
var pres = ppt.ActivePresentation;
var sw=960, sh=540;
var slide = pres.Slides.Add(1, 12); // blank layout
// 배경색 (BGR 포맷 주의: #1B2A4A → 0x4A2A1B)
slide.Background.Fill.ForeColor.RGB = 0x4A2A1B;
// 텍스트박스
var tb = slide.Shapes.AddTextbox(1, 80, 200, 800, 100);
tb.TextFrame.TextRange.Text = '제목';
tb.TextFrame.TextRange.Font.Size = 40;
// 이미지
slide.Shapes.AddPicture('output/chart.png', false, true, 50, 50, 400, 300);
// 저장
pres.SaveAs(require('path').resolve('output/sales_presentation.pptx'));
"
```

### web-live (Huemint API)
```bash
# 팔레트 생성 (Python 사용)
python -c "import urllib.request,json; ..."
# 결과 HTML 저장 후 브라우저 오픈
start "" "output/index.html"
```

## 색상 포맷 규칙

| 스킬 | 색상 포맷 | 예시 |
|------|-----------|------|
| excel-live `--bg` / `--font-color` | RGB hex 문자열 (# 없음) | `2563EB` |
| PPT COM `.RGB` | BGR 정수 (hex) | `0xEB6325` (= #2563EB) |
