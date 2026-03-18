# Excel Live 스킬

열린 Excel에 실시간으로 데이터를 입력하고 서식을 적용합니다. COM(winax) 방식으로 동작합니다.

## CLI

```bash
TOOL=".claude/skills/excel-live/scripts/excel_live_tool.js"

# COM 연결 확인
node $TOOL connect

# 데이터 실시간 입력 (헤더 포함, 한 행씩 딜레이 애니메이션)
node $TOOL write-rows --json '[{"항목":"값"}]' --start A1 --delay 500 --highlight --headers

# 개별 셀 값 쓰기
node $TOOL write-cell A1 "값"

# 수식 입력 (--formula 플래그)
node $TOOL write-cell B20 "=SUM(B5:B19)" --formula

# 서식 적용
node $TOOL format "A1:D1" --bg 2563EB --bold --font-color FFFFFF --align center

# 숫자 포맷 (콤마, 통화, 퍼센트 등)
node $TOOL format "C2:C16" --number-format "#,##0"
node $TOOL format "D2:D16" --number-format "#,##0원"

# 데이터 영역 서식
node $TOOL format "A2:D16" --wrap --valign center --border

# 컬럼 너비
node $TOOL format "A:A" --col-width 22

# 셀 병합
node $TOOL format "A18:D18" --merge --bold --align center

# 파일 저장
node $TOOL save "output/data.xlsx"
```

## 서식 옵션

| 옵션 | 설명 |
|------|------|
| `--bg [색상코드]` | 배경색 (예: 2563EB) |
| `--bold` | 볼드 |
| `--font-size [숫자]` | 폰트 크기 |
| `--font-color [색상코드]` | 글자색 |
| `--align center/left/right` | 가로 정렬 |
| `--valign center/top/bottom` | 세로 정렬 |
| `--wrap` | 텍스트 줄바꿈 |
| `--border` | 테두리 (색상코드 지정 가능) |
| `--col-width [숫자]` | 컬럼 너비 |
| `--row-height [숫자]` | 행 높이 |
| `--number-format [포맷]` | 숫자 포맷 (예: `#,##0`, `#,##0원`, `0.0%`) |
| `--autofit` | 컬럼 너비 자동 맞춤 |
| `--merge` | 셀 병합 |

## 부분 실행 규칙 (CRITICAL)

- 한 번에 하나의 명령만 실행 (전체를 한 번에 넣지 말 것)
- write-rows로 데이터 입력 후, format으로 서식 적용하는 순서
- 이전 명령 결과를 확인하면서 다음 명령 진행

## 데모 시나리오 예시: 주간 매출 보고서

sales_data.md (15개 제품, Product/Quantity/Price) 기반:

```
[1] Excel 열기: app-launcher excel --position left
[2] 데이터 입력: write-rows (제품명, 수량, 단가, 매출액 4컬럼, --delay 300 --highlight --headers)
[3] 합계행 추가: write-cell --formula로 SUM 수식 입력 (예: =SUM(B5:B19))
[4] 헤더 서식: format --bg 2563EB --bold --font-color FFFFFF --align center --row-height 30
[5] 숫자 포맷: format --number-format "#,##0" (단가/매출액 컬럼)
[6] 데이터 영역: format --border --valign center
[7] 합계행 강조: format --bg 1D4ED8 --bold --font-color FFFFFF
[8] 컬럼 너비: format --col-width (각 컬럼)
[9] 저장: save "output/sales_report.xlsx"
```

## 주의사항

- app-launcher로 Excel을 먼저 열어야 함 (**반드시 --position left**)
- write-rows JSON은 반드시 dict 배열 형식
- **합계행은 반드시 `--formula` 플래그로 SUM 등 Excel 수식 사용** (하드코딩 값 금지)
- 색상코드는 RGB hex (예: 2563EB), 도구 내부에서 BGR 변환
- Node.js + winax 필요 (루트 package.json에서 npm install)
