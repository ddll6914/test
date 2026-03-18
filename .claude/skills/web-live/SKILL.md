# Web Live Demo Skill

자연어 요청을 받아 Huemint API 컬러 팔레트 + 단일 index.html 웹페이지를 실시간 생성하는 데모.

## 데모 흐름 (반드시 이 순서)

```
1. 요청 해석 - 핵심 인터랙션 + 섹션 규모 + 분위기 키워드 파악
2. 팔레트 규모 판단 - 1color / 2color / 3color 중 선택
3. 분위기 감지 - BG 고정 여부 + temperature 결정
4. Huemint API 호출 - 후보 팔레트 5개 목록 확인
5. 팔레트 선택 - 주제/분위기와 가장 잘 어울리는 후보 1개를 직접 선택
6. HTML 생성 - 선택한 컬러를 CSS 변수에 적용 후 단일 index.html 완성
7. 브라우저 오픈 - app-launcher 또는 start 명령으로 결과물 확인
```

## 출력 경로

- 생성 파일: `output/index.html`
- 단일 파일 (CSS/JS 모두 인라인)

## STEP 1: 팔레트 규모 자동 판단

| 규모 | 기준 | 색상 구성 | num_colors |
|------|------|---------|-----------|
| **1color** | 단순 랜딩 / 1~2섹션 / 소개 단일 페이지 | 배경 + accent | 2 |
| **2color** | 포트폴리오 / 3~4섹션 / 갤러리 포함 | 배경 + primary + accent | 3 |
| **3color** | 브랜드 / 5섹션 이상 / 다기능 복합 | 배경 + secondary + primary + accent | 4 |

## STEP 2: 분위기 감지 -> BG 고정 여부

**다크 계열 (BG #0d0d0d 고정):**
- 키워드: 포트폴리오, 개발, 어둡게, 블랙, 음악, 앨범, 클럽, 밴드, 콘서트
- palette 첫 번째 값: `"#0d0d0d"` (고정)
- temperature: `1.8`

**그 외 (BG도 AI 선택):**
- 키워드: 카페, 음식, 따뜻, 자연, 밝게, 파스텔, 귀엽게, 소개, 블로그, 취미, 여행, 패션 등
- palette 첫 번째 값: `"-"` (AI가 배경색도 결정)
- temperature: `1.6`

**명시적 지정 우선:** "밝은 배경", "흰 배경", "검정 배경" 등 직접 언급 시 해당 값으로 고정

## STEP 3: Huemint API 호출

Bash 도구로 curl 실행. BG 고정 여부와 팔레트 규모에 맞게 파라미터 조정.

### 1color (num_colors=2):
```bash
curl -s -X POST https://api.huemint.com/color \
  -H "Content-Type: application/json" \
  -d '{
    "mode": "transformer",
    "num_colors": 2,
    "temperature": "1.8",
    "num_results": 10,
    "adjacency": [0, 85, 85, 0],
    "palette": ["-", "-"]
  }' | python -c "
import sys, json, colorsys
d = json.load(sys.stdin)

def max_sat(palette):
    return max(
        colorsys.rgb_to_hsv(
            int(c.lstrip('#')[0:2],16)/255,
            int(c.lstrip('#')[2:4],16)/255,
            int(c.lstrip('#')[4:6],16)/255
        )[1] for c in palette
    )

ranked = sorted(d['results'], key=lambda x: max_sat(x['palette']), reverse=True)
print('=== PALETTE CANDIDATES ===')
for i, r in enumerate(ranked[:5]):
    p = r['palette']
    print(f'[{i+1}] BG={p[0]}  ACCENT={p[1]}  sat={max_sat(p):.2f}')
"
```

### 2color (num_colors=3):
```bash
curl -s -X POST https://api.huemint.com/color \
  -H "Content-Type: application/json" \
  -d '{
    "mode": "transformer",
    "num_colors": 3,
    "temperature": "1.6",
    "num_results": 10,
    "adjacency": [0, 55, 80, 55, 0, 60, 80, 60, 0],
    "palette": ["-", "-", "-"]
  }' | python -c "
import sys, json, colorsys
d = json.load(sys.stdin)

def max_sat(palette):
    return max(
        colorsys.rgb_to_hsv(
            int(c.lstrip('#')[0:2],16)/255,
            int(c.lstrip('#')[2:4],16)/255,
            int(c.lstrip('#')[4:6],16)/255
        )[1] for c in palette
    )

ranked = sorted(d['results'], key=lambda x: max_sat(x['palette']), reverse=True)
print('=== PALETTE CANDIDATES ===')
for i, r in enumerate(ranked[:5]):
    p = r['palette']
    print(f'[{i+1}] BG={p[0]}  PRIMARY={p[1]}  ACCENT={p[2]}  sat={max_sat(p):.2f}')
"
```

### 3color (num_colors=4):
```bash
curl -s -X POST https://api.huemint.com/color \
  -H "Content-Type: application/json" \
  -d '{
    "mode": "transformer",
    "num_colors": 4,
    "temperature": "1.6",
    "num_results": 10,
    "adjacency": [0,45,65,80, 45,0,50,60, 65,50,0,55, 80,60,55,0],
    "palette": ["-", "-", "-", "-"]
  }' | python -c "
import sys, json, colorsys
d = json.load(sys.stdin)

def max_sat(palette):
    return max(
        colorsys.rgb_to_hsv(
            int(c.lstrip('#')[0:2],16)/255,
            int(c.lstrip('#')[2:4],16)/255,
            int(c.lstrip('#')[4:6],16)/255
        )[1] for c in palette
    )

ranked = sorted(d['results'], key=lambda x: max_sat(x['palette']), reverse=True)
print('=== PALETTE CANDIDATES ===')
for i, r in enumerate(ranked[:5]):
    p = r['palette']
    print(f'[{i+1}] BG={p[0]}  SECONDARY={p[1]}  PRIMARY={p[2]}  ACCENT={p[3]}  sat={max_sat(p):.2f}')
"
```

## STEP 4: 팔레트 선택 기준

후보 5개에서 1개 선택. 우선순위:
1. **주제 연관성** - 음악=시원한 다크, 카페=따뜻한 크림/브라운, 자연=그린/베이지
2. **가독성** - BG와 accent 사이 대비 충분한가
3. **채도** - 너무 탁하거나 단조로우면 제외
4. **전체 조화** - 팔레트 내 색상들이 서로 어울리는가

## STEP 5: CSS 변수 적용

```css
:root {
  --color-bg: [BG];
  --color-secondary: [SECONDARY, 없으면 생략];
  --color-primary: [PRIMARY];
  --color-accent: [ACCENT];
  --color-text: [BG luminance < 0.3 -> #ffffff, >= 0.3 -> #111111];
}
```

**폴백 (API 실패 시):**
```css
:root {
  --color-bg: #0d0d0d;
  --color-primary: #ffffff;
  --color-accent: #00ff9d;
  --color-text: #ffffff;
}
```

## STEP 5.5: 폰트 자동 판단

분위기 키워드에 따라 타이틀 폰트 + 본문 폰트 조합을 선택. 모두 Google Fonts CDN 사용.

### 영문 폰트 매핑

| 분위기 | 키워드 | 타이틀 (Display) | 본문 (Body) |
|--------|--------|-----------------|------------|
| **모던/미니멀** | 심플, 깔끔, 모던, 미니멀 | Bebas Neue | Space Mono |
| **테크/개발** | 개발, 코딩, 테크, IT, 해커 | Space Mono | IBM Plex Mono |
| **고급/럭셔리** | 럭셔리, 프리미엄, 고급, 호텔, 와인, 주얼리 | Playfair Display | Cormorant Garamond |
| **클래식/전통** | 클래식, 빈티지, 전통, 올드, 레트로 | Cormorant Garamond | Libre Baskerville |
| **카페/음식** | 카페, 음식, 레스토랑, 베이커리, 디저트, 브런치 | Playfair Display | Lora |
| **자연/친환경** | 자연, 에코, 식물, 가든, 유기농, 힐링 | DM Serif Display | Source Sans 3 |
| **귀여운/캐주얼** | 귀엽, 캐주얼, 재미, 키즈, 펀, 반려동물 | Quicksand | Nunito |
| **패션/뷰티** | 패션, 뷰티, 화장품, 스타일, 매거진 | Cormorant | Raleway |
| **스포츠/에너지** | 스포츠, 운동, 헬스, 에너지, 피트니스 | Oswald | Barlow |
| **음악/클럽** | 음악, 클럽, 앨범, 밴드, 콘서트, DJ | Bebas Neue | Space Grotesk |
| **게임/사이버** | 게임, 사이버, 네온, SF, 메타버스 | Orbitron | Rajdhani |
| **교육/학술** | 교육, 학교, 강의, 학술, 연구, 세미나 | Merriweather | Source Serif 4 |
| **의료/건강** | 병원, 의료, 건강, 클리닉, 약국 | Montserrat | Open Sans |
| **여행/아웃도어** | 여행, 캠핑, 아웃도어, 모험, 배낭 | Abril Fatface | Nunito Sans |
| **부동산/인테리어** | 부동산, 인테리어, 건축, 가구, 공간 | DM Serif Display | DM Sans |
| **웨딩/로맨틱** | 웨딩, 결혼, 로맨틱, 청첩장, 기념일 | Great Vibes | Cormorant Garamond |
| **뉴스/미디어** | 뉴스, 미디어, 신문, 저널, 매거진 | Roboto Condensed | Roboto |
| **금융/비즈니스** | 금융, 은행, 투자, 비즈니스, 컨설팅 | Montserrat | Inter |
| **아트/갤러리** | 아트, 갤러리, 전시, 미술, 디자인 | Bodoni Moda | Space Grotesk |
| **기본 폴백** | (매칭 없음) | Bebas Neue | Space Mono |

### 한글 폰트 매핑

| 분위기 | 키워드 | 타이틀 (Display) | 본문 (Body) |
|--------|--------|-----------------|------------|
| **모던/미니멀** | 심플, 깔끔, 모던, 미니멀 | Noto Sans KR (700) | Noto Sans KR (400) |
| **테크/개발** | 개발, 코딩, 테크, IT | Nanum Gothic (700) | Nanum Gothic Coding |
| **고급/럭셔리** | 럭셔리, 프리미엄, 고급 | Noto Serif KR (700) | Noto Serif KR (400) |
| **클래식/전통** | 클래식, 빈티지, 전통, 한옥 | Nanum Myeongjo (700) | Nanum Myeongjo (400) |
| **카페/음식** | 카페, 음식, 레스토랑, 맛집 | Noto Serif KR (700) | Noto Sans KR (400) |
| **자연/친환경** | 자연, 에코, 식물, 힐링 | Nanum Myeongjo (700) | Noto Sans KR (400) |
| **귀여운/캐주얼** | 귀엽, 캐주얼, 키즈, 펀 | Jua | Gamja Flower |
| **패션/뷰티** | 패션, 뷰티, 화장품, 스타일 | Noto Serif KR (600) | Noto Sans KR (300) |
| **스포츠/에너지** | 스포츠, 운동, 헬스 | Black Han Sans | Noto Sans KR (400) |
| **음악/클럽** | 음악, 클럽, 앨범, 밴드 | Black Han Sans | Noto Sans KR (400) |
| **게임/사이버** | 게임, 사이버, 네온, SF | East Sea Dokdo | Noto Sans KR (400) |
| **교육/학술** | 교육, 학교, 강의, 학술 | Nanum Myeongjo (700) | Noto Sans KR (400) |
| **의료/건강** | 병원, 의료, 건강 | Noto Sans KR (700) | Noto Sans KR (400) |
| **여행/아웃도어** | 여행, 캠핑, 아웃도어 | Do Hyeon | Noto Sans KR (400) |
| **부동산/인테리어** | 부동산, 인테리어, 건축 | Noto Serif KR (600) | Noto Sans KR (300) |
| **웨딩/로맨틱** | 웨딩, 결혼, 로맨틱 | Nanum Myeongjo (400) | Nanum Myeongjo (400) |
| **뉴스/미디어** | 뉴스, 미디어, 신문 | Noto Sans KR (900) | Noto Sans KR (400) |
| **금융/비즈니스** | 금융, 투자, 비즈니스 | Noto Sans KR (700) | Noto Sans KR (400) |
| **아트/갤러리** | 아트, 갤러리, 전시, 미술 | Nanum Myeongjo (700) | Noto Sans KR (300) |
| **손글씨/감성** | 일기, 편지, 감성, 손글씨 | Nanum Pen Script | Gowun Dodum |
| **기본 폴백** | (매칭 없음) | Noto Sans KR (700) | Noto Sans KR (400) |

### 폰트 적용 규칙

1. **영문+한글 조합**: 영문 display + 한글 body를 함께 사용 (font-family fallback 순서)
2. **한글 콘텐츠 비중이 높으면**: 한글 타이틀 폰트를 우선 적용
3. **영문 콘텐츠 비중이 높으면**: 영문 타이틀 폰트를 우선 적용
4. **letter-spacing**: 영문 0.05em 이상, 한글 -0.02em~0.02em (한글은 넓히면 어색)
5. **line-height**: 영문 1.4~1.6, 한글 1.6~1.9 (한글이 더 넓어야 가독성 좋음)
6. **font-weight**: 타이틀은 700 이상, 본문은 400 기본

### CSS 적용 예시

```css
/* 카페/음식 테마 예시 */
@import url('https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700;900&family=Lora:wght@400;600&family=Noto+Serif+KR:wght@700&family=Noto+Sans+KR:wght@400&display=swap');

:root {
  --font-title: 'Playfair Display', 'Noto Serif KR', serif;
  --font-body: 'Lora', 'Noto Sans KR', sans-serif;
}

h1, h2, h3 {
  font-family: var(--font-title);
  letter-spacing: 0.05em;
}

body, p {
  font-family: var(--font-body);
  letter-spacing: 0.01em;
  line-height: 1.8;
}
```

## STEP 6: HTML 생성 규칙

### 필수 사항
- **단일 index.html** - CSS/JS 모두 인라인
- Google Fonts: Bebas Neue (타이틀) + Space Mono (본문)
- letter-spacing: 0.05em 이상
- 모바일 반응형
- cursor:pointer + hover 피드백
- 스크롤 페이지 -> 진행 바 자동 포함
- 모든 인터랙션 transition 0.3s 이상

### 허용 라이브러리 (CDN)

| 인터랙션 | 라이브러리 | CDN |
|---------|---------|-----|
| 스크롤 등장 (간단) | AOS | `https://unpkg.com/aos@2.3.1/dist/aos.js` |
| 정밀 스크롤 / stagger | GSAP + ScrollTrigger | `https://cdnjs.cloudflare.com/ajax/libs/gsap/3.12.2/gsap.min.js` |
| 슬라이더 / 드래그 | Swiper.js | `https://cdn.jsdelivr.net/npm/swiper@11/swiper-bundle.min.js` |

### 이미지
- `https://loremflickr.com/{width}/{height}/{keyword}`
- `https://picsum.photos/seed/{N}/{width}/{height}`

### 60fps 유지 원칙
- transform / opacity 만 애니메이션
- scroll / mousemove -> requestAnimationFrame 래핑
- lerp 보간 적용
- will-change: transform 은 실제 요소에만

### 용어 매핑

| 용어 | 기술 구현 |
|------|---------|
| 박스 | div + padding + border-radius 8~16px |
| 테두리 | border: 2px solid |
| 그림자 | box-shadow: 0 4px 20px rgba(0,0,0,0.2) |
| 스크롤하면 나타나게 | AOS data-aos 또는 GSAP ScrollTrigger |
| 스크롤 따라 움직이게 | GSAP ScrollTrigger scrub |
| 클릭하면 바뀌게 | addEventListener('click') + class toggle |
| 드래그 | Swiper.js 또는 mouse event |
| 마우스 따라 | mousemove + lerp 보간 |
| 슬라이더 / 넘기기 | Swiper.js |
| 가운데 | flexbox center |
| 나란히 | flexbox + gap |
| 가득 차게 | width:100%, height:100vh, object-fit:cover |

## 금지 사항

- 다중 파일 분리 금지 (반드시 단일 index.html)
- jQuery 금지
- API 호출 생략 금지 (반드시 Huemint 호출)
- 빈 화면 금지
- top/left/width 직접 애니메이션 금지
- 코드에 이모지 사용 금지

## 브라우저 오픈

생성 완료 후:
```bash
start "" "output/index.html"
```
