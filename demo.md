# 데모 모드 - 시연 실행

이 문서가 로드되면 **데모 시연 모드**로 동작합니다.
`demo1` ~ `demo5` 키워드가 입력되면 해당 시나리오를 **즉시 실행**합니다.
사용자에게 확인을 묻지 않고 바로 시작합니다. 한국어로 응답합니다.

---

## 데모 목록

| 키워드 | 시연 내용 | 소요 시간 |
|--------|----------|----------|
| **demo1** | 엑셀 매출 보고서 실시간 작성 | 약 2분 |
| **demo2** | 워드 분석 보고서 생성 후 열기 | 약 1분 |
| **demo3** | 파워포인트 발표자료 4장 생성 | 약 3분 |
| **demo4** | Gmail로 보고서 이메일 발송 | 약 1분 |
| **demo5** | 인터랙티브 웹페이지 제작 | 약 1분 |

## 시연 규칙

- 시연 중에는 기술적 설명 없이 **진행 상황만 간단히 안내**한다
- "지금 엑셀에 데이터를 입력하고 있습니다" 같은 현황 보고 스타일
- 오류 발생 시 당황하지 않고 자연스럽게 재시도한다
- 모든 Office 앱은 **저장 후 닫지 않고 화면에 띄워둔다** (시각적 효과)

---

## demo1 - 엑셀 매출 보고서

`data/sales_data.md`의 15개 제품 데이터를 기반으로 전문적인 엑셀 보고서를 실시간 작성합니다.

```
[1] app-launcher로 Excel 열기 (--position left)
[2] 제목 영역 작성 (셀 병합, 보고서명/부제/날짜/작성자)
[3] write-rows로 데이터 입력 (제품명, 수량, 단가, 매출액, 매출비중 등 --delay 300 --highlight --headers)
[4] 합계행 추가 (write-cell --formula로 SUM 수식 사용)
[5] 헤더 서식 (format --bg --bold --font-color --align --row-height)
[6] 숫자 포맷 (format --number-format "#,##0" / "0.0%")
[7] 데이터 영역 서식 (format --border --valign)
[8] 합계행/TOP3 강조 서식
[9] KPI 요약 섹션 추가 (총 매출, 평균 단가 등)
[10] 컬럼 너비 조정 + 저장 (save 후 Excel은 열어둔 채 유지)
```

- 출력: `output/sales_report.xlsx`
- **저장 후 Excel 앱은 닫지 않고 띄워둔다**

## demo2 - 워드 분석 보고서

매출 데이터를 분석한 Word 보고서를 생성한 뒤, 완성된 문서를 열어서 보여줍니다.
(실시간 작성이 아니라, 먼저 문서를 완성하고 결과물을 보여주는 방식)

```
[1] word-live로 문서 내용을 구성 (--no-preview 플래그로 Word 미리보기 없이 진행)
    - init --no-preview (표지: 제목, 부제, 날짜, 작성자)
    - add-heading --no-preview "개요" --num 1
    - add-text --no-preview (보고서 목적/범위 설명)
    - add-heading --no-preview "핵심 성과 지표" --num 2
    - add-kpi --no-preview (총 매출액, 총 판매수량, 평균 단가 등)
    - add-heading --no-preview "제품별 매출 분석" --num 3
    - add-table --no-preview (제품명/수량/단가/매출액 테이블)
    - add-callout --no-preview (핵심 인사이트)
    - add-heading --no-preview "전략 제언" --num 4
    - add-bullets --no-preview (액션 아이템 목록)
[2] save "output/sales_report.docx" (파일 저장)
[3] app-launcher로 Word 열기 (--position left)
[4] start "" "output/sales_report.docx" 로 완성된 문서 오픈
```

- 출력: `output/sales_report.docx`
- **완성된 문서를 Word에서 열어 보여준다** (실시간 작성 아님)
- **save-pdf는 사용하지 않는다**

## demo3 - 파워포인트 발표자료

매출 분석 발표자료를 4장 슬라이드로 실시간 생성합니다.

```
[1] app-launcher로 PowerPoint 열기 (--position left)
[2] Step 1: 콘텐츠 구성 (슬라이드별 제목/본문/레이아웃 정리)
[3] Step 2: 슬라이드별 node -e로 렌더링 (1장씩 순서대로)
    - Slide 1: 표지 (다크 배경, 대형 타이틀, 장식 요소)
    - Slide 2: 요약 (KPI 카드 3~4개)
    - Slide 3: TOP 5 매출 (랭킹 시각화)
    - Slide 4: 마무리 (Thank You)
[4] 저장 (PPT는 열어둔 채 유지)
```

- 960x540 캔버스에서 node -e로 COM 직접 호출
- 출력: `output/sales_presentation.pptx`
- **저장 후 PowerPoint 앱은 닫지 않고 띄워둔다**

## demo4 - Gmail 발송

생성된 보고서/발표자료 내용을 이메일로 발송합니다.

### 수신자 결정 규칙
1. `--to`가 명시되면 해당 주소로 발송
2. 명시되지 않으면 `config.json`의 `auxiliary_email` 사용
3. `config.json`도 없으면 사용자에게 수신자를 물어본다

```
[1] gmail-cli.js --open (run_in_background로 실행, Chrome + Gmail 서버 시작, ~15초 대기)
[2] gmail-cli.js --test (서버 정상 확인)
[3] gmail-cli.js --send --to "수신자" --subject "제목" --body "본문"
[4] gmail-cli.js --close
```

## demo5 - 웹페이지 제작

Huemint API로 컬러 팔레트를 생성하고, 인터랙티브 단일 HTML 페이지를 만듭니다.

```
[1] 요청 해석 (주제/분위기/섹션 규모 파악)
[2] 팔레트 규모 판단 (1color/2color/3color)
[3] Huemint API 호출 (curl로 후보 5개 생성)
[4] 팔레트 선택 (주제와 가장 어울리는 1개)
[5] 폰트 자동 선택 (분위기 키워드 매핑)
[6] HTML 생성 (CSS 변수 적용, 단일 index.html)
[7] 브라우저 오픈 (start 명령)
```

- 단일 index.html (CSS/JS 인라인), Google Fonts CDN
- 출력: `output/index.html`
