# App Launcher 스킬

Office 앱(Excel/Word/PowerPoint)을 열고, 화면 위치를 지정하고, 저장 없이 종료합니다.

## CLI

```bash
# 앱 목록 확인 (실행 중 여부 포함)
node .claude/skills/app-launcher/scripts/app_launcher.js list

# 앱 열기 + 화면 배치
node .claude/skills/app-launcher/scripts/app_launcher.js open --app excel --position left
node .claude/skills/app-launcher/scripts/app_launcher.js open --app word --position left
node .claude/skills/app-launcher/scripts/app_launcher.js open --app powerpoint --position left

# 앱 종료 (저장 팝업 없이)
node .claude/skills/app-launcher/scripts/app_launcher.js close --app excel
node .claude/skills/app-launcher/scripts/app_launcher.js close --app word
node .claude/skills/app-launcher/scripts/app_launcher.js close --app powerpoint
```

## position 옵션

- `left`: 화면 좌측 절반 (960x1080)
- `right`: 화면 우측 절반
- `full`: 전체 화면

## 주의사항

- Node.js + koffi + winax 필요 (루트 package.json에서 npm install)
- 앱이 이미 실행 중이면 open은 창 배치만 수행
- close는 COM으로 저장 팝업 없이 강제 종료
