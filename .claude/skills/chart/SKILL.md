# Chart 스킬

차트 이미지(.png) 생성에 이 스킬을 사용하세요.

## 사용법

```bash
# 막대그래프 생성
node .claude/skills/chart/scripts/chart_tool.js --bar --data '<JSON>' --title "제목" --output output/chart.png

# 파이차트 생성
node .claude/skills/chart/scripts/chart_tool.js --pie --data '<JSON>' --title "제목" --output output/chart.png

# 라인차트 생성
node .claude/skills/chart/scripts/chart_tool.js --line --data '<JSON>' --title "제목" --output output/chart.png
```

## 데이터 형식

```json
[
  {"label": "항목명", "value": 숫자},
  {"label": "항목명2", "value": 숫자}
]
```

## 주의사항

- output 폴더가 존재해야 함
- 이미지 포맷은 PNG
- label은 차트에 표시될 항목명
