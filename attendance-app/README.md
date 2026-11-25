# 직원 근태 확인표 — JavaScript 버전

화면, 근태 계산, 엑셀 저장을 JavaScript로 통일했습니다. Python을 설치하거나 `.py` 파일을 함께 배포할 필요가 없습니다. 화면은 Electron으로 실행하며 별도 서버나 데이터베이스는 사용하지 않습니다. React, TypeScript, 프런트엔드 번들러도 사용하지 않습니다.

## 처음 실행하기

설치부터 차근차근 따라 하려면 [처음시작하기.md](처음시작하기.md)를 읽으세요.

1. 개발할 컴퓨터에 Node.js 24 이상을 설치합니다.
2. VS Code 또는 사용하는 AI 코딩 도구에서 **이 attendance-app 폴더**를 엽니다.
3. 터미널에서 아래 명령을 실행합니다. PowerShell 실행 정책의 영향을 피하려고 `npm.cmd`로 적었습니다.

```powershell
npm.cmd ci
npm.cmd start
```

`npm ci`는 처음 한 번, 또는 package-lock.json이 변경된 경우에 실행합니다. 앱 소스를 고쳤으면 창을 닫고 `npm.cmd start`로 다시 실행하세요.

## 사용자에게 전달할 EXE 만들기

```powershell
npm.cmd test
npm.cmd run build
```

`release/AttendanceApp-JS-1.0.0.exe`가 만들어집니다. 사용자는 Node.js나 Python을 설치하지 않아도 됩니다. `작업반설정.txt`를 같이 주려면 EXE 옆에 놓으세요. 앱에서도 다른 설정 파일을 선택할 수 있습니다. 다운로드가 필요한 첫 설치·첫 빌드에는 인터넷이 필요합니다. 실행 중인 EXE를 덮어쓸 수 없으면 이전 앱을 종료한 뒤 다시 빌드하세요.

## 어디를 수정하면 되나요?

| 하고 싶은 수정 | 파일 |
|---|---|
| 출퇴근 기준·점심·연장 인정 단위·인쇄 인원수 | `src/rules.js` |
| 지각·조퇴·휴일·기록 누락 계산 | `src/core.js` |
| 엑셀 열·테두리·색상·합계·인쇄 설정 | `src/excel.js` |
| 화면에 보이는 문구와 배치 | `src/index.html` |
| 화면의 색·글자 크기·간격 | `src/styles.css` |
| 화면 버튼의 동작 | `src/renderer.js` |
| 파일 대화상자·작업 실행·완료 알림 | `src/main.js` |
| 화면과 파일 기능의 연결 | `src/preload.js` |
| 계산을 바꾼 뒤 확인할 예제 | `test/core.test.js`, `test/excel.test.js` |
| EXE 파일명·버전·빌드 설정 | `package.json` |

AI에게는 “README.md와 src/rules.js를 읽고, 기존 테스트를 유지하면서 ○○를 바꿔줘. 수정 후 npm test와 npm run check를 실행해줘”처럼 요청하세요. `node_modules`와 `release`는 수정하지 않습니다.

## 유지해야 하는 계산 규칙

- 평일 정상근무 08:30~17:30. 점심 12:30~13:30 제외.
- 연장 18:00~22:00. 1분 허용 후 30분 단위 버림: 28분→0, 29분→0.50, 58분→0.50, 59분→1.00.
- 22시 이후는 야간에 별도 표시. 익일 퇴근은 자동 추정하지 않고 확인 경고.
- 휴일근무의 주간 인정시간은 연장에 포함. 야간과 중복 합산하지 않음.
- 지각·외출·조퇴 합산. 10:38 출근은 128/60→2.13. 외출여부만으로 시간을 추정하지 않음. `외출시간`이 있으면 시:분 또는 숫자 분 단위로 읽음.
- 일별 시간은 소수 셋째 자리부터 버림. 월 합계는 표시된 일별 값을 합산. 예: 2.13+2.13=4.26.
- 결근은 비고에 표시. 출근만 누락되면 퇴근으로 확인되는 연장·야간만 표시하고 나머지는 빈칸. 기록 누락은 비고와 완료 알림에 표시.
- 휴일명·휴일근무·연장근무·조퇴 판정은 비고에서 제외. 연차와 필요한 사용자 메모는 유지.
- 헤더 이름으로 읽으므로 사용자가 L열 등을 끼워 넣어도 대응.

## 작업반 설정과 인쇄

```text
조립반:홍길동,김철수
가공반:이영희
```

엑셀 내부의 이름 열과 일치해야 합니다. 파일명과는 무관합니다. 미등록 직원은 경고 없이 `미지정` 시트에 들어갑니다. 동명이인은 이름으로 임의 배정하지 않고 오류로 안내합니다.

작업반별 시트, 세로 날짜와 가로 직원별 4열(연장/야간/지각·외출·조퇴/비고), 월 합계, 확인 서명란을 만듭니다. 전체 테두리와 직원 사이 굵은 선을 적용합니다. 주말·원본의 휴일만 색칠하고 A4 가로로 3명씩 인쇄하도록 설정합니다.

## 확인 명령

```powershell
npm.cmd test
npm.cmd run check
```

화면 없이 실제 원본으로 저장 기능을 검사할 때:

```powershell
node scripts/smoke.js "원본.xlsx" "결과.xlsx"
```

기존 Python 버전과 EXE는 상위 폴더에 남아 있습니다. 앞으로 수정할 소스는 이 폴더입니다.

개발 참고: [Electron 화면 연결](https://www.electronjs.org/docs/latest/tutorial/tutorial-preload), [Electron IPC](https://www.electronjs.org/docs/latest/tutorial/ipc), [EXE 빌드](https://www.electron.build/docs/targets/), [ExcelJS](https://github.com/exceljs/exceljs).
