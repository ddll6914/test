# PPT Live 스킬

열린 PowerPoint에 실시간으로 슬라이드를 생성합니다. COM(winax) 방식으로 동작합니다.

## 작업 워크플로우 (2단계 필수)

### Step 1: 콘텐츠 구성 (먼저)
슬라이드를 만들기 **전에** 반드시 내용을 먼저 구조화한다.
각 슬라이드의 제목, 본문, 레이아웃 타입, 디자인 힌트를 정리.

```markdown
# 프레젠테이션 콘텐츠

## Slide 1 - 표지
- layout: title-cover (진한 배경 + 대형 타이틀)
- title: "AI 에이전트 라이브 데모"
- subtitle: "Excel, Word, PowerPoint 실시간 자동화 시스템"
- footer: "2026.03.05 | 우희 인더스트리"

## Slide 2 - 목차
- layout: numbered-list (번호 카드 4개)
- items:
  1. 프로젝트 개요 | AI 에이전트 데모 배경과 목적
  2. 핵심 기술 스택 | koffi, winax, Node.js 기반
  3. 라이브 데모 | Excel + Word + PPT 실시간 생성
  4. 향후 로드맵 | Gmail 연동 및 확장 계획

## Slide 3 - 핵심 기술 스택
- layout: 3-column-cards (카드 3개 가로 배치)
- cards:
  - koffi | Win32 API | Win32 API를 Node.js에서 직접 호출
  - winax | COM 자동화 | Office 앱 COM 연결, 실시간 데이터 입력
  - Node.js | 통합 런타임 | 모든 스킬을 단일 런타임으로 통합
```

### Step 2: 슬라이드 렌더링 (이후)
콘텐츠 구성이 완료되면, `node -e`로 COM API를 호출하여 실제 슬라이드를 생성.
각 슬라이드마다 960x540 캔버스에서 요소를 직접 배치한다.

**슬라이드별 부분 실행 (CRITICAL)**:
- 전체를 한 번에 넣지 말고, **슬라이드 1개씩** `node -e`로 실행
- 매번 `winax.Object('PowerPoint.Application')` + `ppt.ActivePresentation`으로 접근
- 이전 슬라이드 결과를 확인하면서 다음 슬라이드 진행

```
[1] node -e "... Slide 1 표지 생성 ..."
[2] node -e "... Slide 2 목차 생성 ..."
[3] node -e "... Slide 3 핵심 기술 ..."
[4] ... 반복
```

**왜 2단계인가?**
- "무엇을 보여줄까"와 "어떻게 배치할까"를 분리하면 품질이 올라감
- 콘텐츠를 먼저 정리하면 슬라이드 수, 정보량, 흐름을 최적화 가능
- 좌표 계산에 집중하기 전에 메시지가 명확해야 함

## 핵심 원칙: 직접 요소 배치 방식

PPT는 자유 캔버스(960x540pt)이므로 **CLI 도구의 고정 레이아웃 대신, node -e로 COM API를 직접 호출**하여 요소를 하나하나 배치한다.

HTML/CSS로 레이아웃을 잡듯이:
- 캔버스 크기(960x540)를 기준으로 좌표(x, y)와 크기(width, height) 계산
- 배경, 도형, 텍스트박스, 라인 등을 개별적으로 추가
- 폰트, 색상, 정렬을 요소별로 세팅

## COM 연결 기본 코드

```javascript
var winax = require('winax');
var ppt = new winax.Object('PowerPoint.Application', {activate:true});
var pres = ppt.ActivePresentation;
var sw = 960, sh = 540; // slide width/height (points)
```

## 슬라이드 관리

```javascript
// 빈 슬라이드 추가 (layout 12 = blank)
var slide = pres.Slides.Add(슬라이드번호, 12);

// 기존 슬라이드 삭제
pres.Slides.Item(번호).Delete();

// 슬라이드 접근
var slide = pres.Slides.Item(번호);

// 저장
pres.SaveAs("C:\\path\\to\\output.pptx");
```

## 배경 설정

```javascript
slide.FollowMasterBackground = false;
slide.Background.Fill.Solid();
slide.Background.Fill.ForeColor.RGB = 0x4A2A1B; // BGR 형식! (#1B2A4A)
```

## 도형 추가 (AddShape)

```javascript
// 사각형 (type 1 = msoShapeRectangle)
var rect = slide.Shapes.AddShape(1, x, y, width, height);
rect.Fill.Solid();
rect.Fill.ForeColor.RGB = 0x4A2A1B;
rect.Line.Visible = false;

// 둥근 사각형 (type 5 = msoShapeRoundedRectangle)
var card = slide.Shapes.AddShape(5, x, y, w, h);

// 그림자 효과
card.Shadow.Visible = true;
card.Shadow.Transparency = 0.8;
card.Shadow.Blur = 8;
card.Shadow.OffsetX = 0;
card.Shadow.OffsetY = 2;

// 자유형 도형 (삼각형 등)
var fb = slide.Shapes.BuildFreeform(0, startX, startY);
fb.AddNodes(0, 0, x2, y2);
fb.AddNodes(0, 0, x3, y3);
fb.AddNodes(0, 0, startX, startY); // close
var shape = fb.ConvertToShape();
shape.Fill.Transparency = 0.4; // 반투명
```

## 텍스트박스 추가 (AddTextbox)

```javascript
// AddTextbox(orientation, left, top, width, height)
// orientation: 1 = msoTextOrientationHorizontal
var box = slide.Shapes.AddTextbox(1, x, y, width, height);
box.TextFrame.WordWrap = true;
box.TextFrame.AutoSize = 0; // 자동 크기 조절 끔
box.TextFrame.TextRange.Text = "텍스트 내용";
box.TextFrame.TextRange.Font.Name = "Noto Sans KR";
box.TextFrame.TextRange.Font.Size = 20;
box.TextFrame.TextRange.Font.Bold = true;
box.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF;

// 정렬
box.TextFrame.TextRange.ParagraphFormat.Alignment = 1; // 1=left, 2=center, 3=right

// 줄 간격
box.TextFrame.TextRange.ParagraphFormat.SpaceAfter = 6;
```

## 라인 추가 (AddLine)

```javascript
var line = slide.Shapes.AddLine(x1, y1, x2, y2);
line.Line.ForeColor.RGB = 0xE8A030;
line.Line.Weight = 3;
```

## 이미지 추가 (AddPicture)

```javascript
var pic = slide.Shapes.AddPicture("C:\\path\\to\\image.png", false, true, x, y, width, height);
pic.LockAspectRatio = true;
```

## 디자인 시스템

### 색상 팔레트 (BGR 형식)

PowerPoint COM은 **BGR** 순서. HTML #RRGGBB를 뒤집어야 한다.

| 이름 | BGR | HTML | 용도 |
|------|-----|------|------|
| BG_DARK | `0x4A2A1B` | #1B2A4A | 진한 배경 (표지, 섹션 헤더) |
| BG_LIGHT | `0xF5F0EB` | #EBF0F5 | 밝은 배경 (카드, 콘텐츠) |
| ACCENT | `0xE8A030` | #30A0E8 | 강조색 (라인, 뱃지, 하이라이트) |
| WHITE | `0xFFFFFF` | #FFFFFF | 텍스트 (어두운 배경 위) |
| TEXT_DARK | `0x333333` | #333333 | 텍스트 (밝은 배경 위) |
| TEXT_MUTED | `0x999999` | #999999 | 보조 텍스트, 캡션 |
| CARD_BG | `0xFFFFFF` | #FFFFFF | 카드 배경 |
| CARD_SHADOW | 투명도 0.8 | - | 카드 그림자 |

색상은 콘텐츠와 브랜드에 맞게 자유롭게 변경 가능. 위 팔레트는 기본 참고용.

### 폰트 권장

| 용도 | 폰트 | 크기 | 스타일 |
|------|------|------|--------|
| 대형 타이틀 | Noto Sans KR | 36~44pt | Bold |
| 섹션 제목 | Noto Sans KR | 26~32pt | Bold |
| 본문/설명 | Noto Sans KR | 14~20pt | Regular |
| 캡션/푸터 | Noto Sans KR | 10~12pt | Regular |
| 영문/숫자 강조 | Segoe UI | - | Bold |

## winax 컬렉션 접근 규칙 (CRITICAL)

winax에서 COM 컬렉션 인덱스 접근 시 반드시 `.Item()` 사용:
```javascript
// OK
pres.Slides.Item(1)
slide.Shapes.Item(j)
slide.Shapes.Placeholders.Item(2)
rng.Borders.Item(-3)

// ERROR - "'Item'은(는) 속성이 아닙니다" 발생
pres.Slides(1)        // X
slide.Shapes(j)       // X
rng.Borders(-3)       // X
```

메서드 호출은 괄호 직접 사용 OK:
```javascript
slide.Shapes.AddShape(1, x, y, w, h)  // OK (메서드)
slide.Shapes.AddTextbox(1, x, y, w, h) // OK (메서드)
pres.Slides.Add(index, layout)          // OK (메서드)
```

## 슬라이드 디자인 가이드

### 레이아웃 계획 (960x540 캔버스)
슬라이드를 만들기 전에 HTML처럼 레이아웃을 먼저 구상:
- 상단 영역 (0~70pt): 제목 스트립
- 콘텐츠 영역 (80~480pt): 본문/카드/차트
- 하단 영역 (490~540pt): 페이지 번호/푸터

### 폰트 권장
- 한국어: "Noto Sans KR" (기본), "Malgun Gothic" (대체)
- 영문/숫자: "Segoe UI" 또는 "Noto Sans KR"
- 제목: 26~44pt Bold, 본문: 12~20pt Regular

### 여백/간격 권장
- 좌우 여백: 50~80pt
- 카드 간격: 20~30pt
- 텍스트 상하 패딩: 15~20pt

### 총 슬라이드 수
- 7~9장 (발표 10~15분 기준)

## 레이아웃 설계 원칙

패턴을 암기하지 말고, 콘텐츠에 맞게 매번 자유롭게 설계한다.

### 설계 사고 프로세스
1. **콘텐츠 분석**: 이 슬라이드에 들어갈 정보가 뭔지 파악
2. **구조 결정**: 정보 성격에 맞는 배치 구상 (리스트? 비교? 도식? 이미지 중심?)
3. **좌표 계산**: 960x540 캔버스에서 여백/간격/크기를 산출
4. **요소 배치**: 배경 → 구조 도형 → 텍스트 → 장식 순서로 추가

### 좌표 계산 팁
- **균등 분할**: N개 항목 가로 배치 시 `itemW = (960 - 좌우여백*2 - gap*(N-1)) / N`, `startX = 여백`
- **세로 배치**: 항목 높이 + 간격으로 stride 계산, `y = startY + i * stride`
- **중앙 정렬**: `x = (960 - 요소width) / 2`
- **하단 고정**: `y = 540 - 여백 - 요소height`

### 자유 설계 시 주의할 점
- 요소 간 겹침 주의 (텍스트박스끼리 좌표 충돌 확인)
- 여백 최소 40pt 이상 유지 (너무 빡빡하면 답답함)
- 한 슬라이드에 텍스트 과다 금지 (핵심 메시지 3~5개)

## CLI 도구 (간단한 작업용)

직접 요소 배치가 불필요한 간단한 작업에는 CLI 사용 가능:

```bash
# COM 연결 확인
node .claude/skills/ppt-live/scripts/ppt_live_tool.js connect

# 저장
node .claude/skills/ppt-live/scripts/ppt_live_tool.js save "output/presentation.pptx"
```

## 주의사항

- app-launcher로 PowerPoint를 먼저 열어야 함 (**반드시 --position left**)
- `node -e`는 슬라이드 1개씩 부분 실행 (전체를 한 번에 넣지 말 것)
- Node.js + winax 필요 (루트 package.json에서 npm install)
- 색상은 반드시 BGR 형식으로 변환
- 컬렉션 접근은 반드시 .Item() 사용
- `node -e`에서 `!==`, `!=` 등 bash 특수문자 주의 (`!` 이스케이프 필요)
