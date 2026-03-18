# Gmail 스킬

이메일 관련 요청을 받으면 이 스킬의 스크립트를 사용하세요.

## 사전 요구사항

- Chrome 브라우저 설치 (시스템에 설치된 Chrome 자동 탐지)
- Node.js (puppeteer-core 사용)

## 아키텍처

서버/클라이언트 구조로 동작합니다:
- `gmail_server.js`: HTTP 서버가 Chrome 브라우저를 소유하고 Gmail 페이지를 제어
- `gmail-cli.js`: CLI 클라이언트가 서버에 HTTP 요청을 보내 명령 실행

## 사용 가능한 명령어

### 서버 시작 (Chrome + Gmail 열기)
```bash
node .claude/skills/gmail/scripts/gmail-cli.js --open
```
백그라운드에서 gmail_server.js를 실행하고, Chrome으로 Gmail 받은편지함을 엽니다.

### 서버 상태 확인
```bash
node .claude/skills/gmail/scripts/gmail-cli.js --test
```

### 메일 목록 조회
```bash
node .claude/skills/gmail/scripts/gmail-cli.js --list
```
받은편지함 메일 목록을 JSON으로 출력합니다.

### 메일 읽기
```bash
node .claude/skills/gmail/scripts/gmail-cli.js --read --index 0
```
지정한 index의 메일 상세를 JSON으로 출력합니다.

### 이메일 발송
```bash
node .claude/skills/gmail/scripts/gmail-cli.js --send --to "email@example.com" --subject "제목" --body "본문 내용"
```

### CC 추가
```bash
node .claude/skills/gmail/scripts/gmail-cli.js --send --to "email@example.com" --cc "cc@example.com" --subject "제목" --body "본문 내용"
```

### 서버 종료 (Chrome 닫기)
```bash
node .claude/skills/gmail/scripts/gmail-cli.js --close
```

## 작업 흐름 (반드시 이 순서대로 실행)

1. `--open`을 Bash의 `run_in_background: true`로 실행 (Chrome + Gmail이 열림, 약 15초 소요)
2. `--test`로 서버 정상 구동 확인
3. 사용자의 요청에서 수신자, 목적, 내용을 파악
4. 필요시 `--list`로 받은편지함 확인, `--read`로 메일 상세 확인
5. `--send`로 즉시 발송 (별도 확인 불필요)
6. 발송 결과를 사용자에게 보고
7. `--close`로 서버 종료

## 주의사항

- **`--open`은 반드시 Bash의 `run_in_background: true`로 실행** (서버가 포그라운드로 동작하므로)
- body에 줄바꿈이 필요하면 \n 사용
- 서버 포트: 3101 (localhost)
- 사용자에게 확인을 묻지 말고 즉시 실행할 것
- 첫 사용 시 `--setup`으로 Gmail 로그인 필요 (Chrome이 열리면 로그인 후 브라우저 닫기)
