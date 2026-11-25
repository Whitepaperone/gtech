# 이 앱을 수정하는 AI를 위한 안내

- 이 프로젝트는 JavaScript + Electron + ExcelJS 앱입니다. Python이나 외부 Node 서비스, React 빌드 체계를 추가하지 마세요.
- README.md의 계산 규칙과 사용자의 최신 요구를 우선합니다.
- 근무시간 상수는 src/rules.js, 계산은 src/core.js, 엑셀 서식은 src/excel.js에 둡니다.
- 빈 기록은 0으로 바꾸지 않습니다. 일별 버림 처리한 값만 월 합계에 더합니다.
- 작업반 미등록 경고를 다시 추가하지 마세요. 미등록자는 미지정 시트에 둡니다.
- 계산을 변경하면 해당 경계값 테스트를 추가·수정하고 npm test와 npm run check를 실행합니다.
- package-lock.json을 유지하고 설치는 npm ci를 사용합니다.
- Electron의 contextIsolation과 sandbox를 유지하고 renderer에 Node.js 권한을 열지 마세요.
- src와 설명 문서를 수정하세요. node_modules, release, 기존 Python 파일은 소스 수정 대상이 아닙니다.
