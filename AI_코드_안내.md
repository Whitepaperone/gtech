# AI를 위한 프로그램 파일 안내

기준 위치는 이 문서가 있는 `프로그램개발` 폴더이며, 아래 경로는 모두 그 폴더 기준이다. 이 문서는 2026-11-24에 확인한 소스 구조를 설명한다. 파일이 이동·추가되면 실제 코드를 다시 확인하고 이 안내도 갱신한다. 하위 폴더의 `AGENTS.md` 등 별도 작업 지침이 있으면 해당 범위에서 함께 따른다.

## 전체 구성과 연결

- `업무용_Python/`: 생산계획, BOM, MRP, 데이터베이스, 근태 관련 Python 프로그램. 각 폴더에서 실행할 수 있도록 공통 코드 검색 경로를 설정한 파일이 있다.
- `production_web/`: 기존 Python 코드와 근무일 DB를 사용하는 FastAPI 기반 로컬 웹 시제품. 아직 다중 사용자 운영용 서비스가 아니다.
- `coa-api/`: 사내 ERP Firebird DB를 읽어 수주·출고 데이터를 제공하는 Node.js API. 스냅샷과 처리 이력은 파일로 별도 관리한다.
- `attendance-app/`: Electron으로 만든 JavaScript 근태 앱. Python 근태 프로그램과 별도 구현이다.
- `단일파일 버전/`: BOM 비교기 독립 실행용 과거 소스. 현재 폴더형 코드와 자동 동기화되지 않는다.
- `dist/`, `build/`, `attendance-app/release/`, `outputs/`, `excel_watch/`: 실행 파일, 빌드 중간물 또는 업무·검증 결과물. 소스 변경이 기존 EXE에 자동 반영되지는 않는다.

주요 흐름은 `coa-api` → `common/ApiClient.py` → `COA.py`·`plan/ShipmentChanges.py`, `plan/ExtractPlan.py` → 생산계획·MES·MRP 도구, `DB/`의 MES·ERP 기준정보 → BOM 편집 및 비교, `common/WorkCalendar.py` → CORE 작업지시·`production_web`이다. 각 데이터베이스는 별도이며 아직 통합 DB가 아니다.

## 업무용_Python: 공통 및 독립 프로그램

| 파일 | 역할 |
|---|---|
| `업무용_Python/app_config.json` | 생산계획 추출, API 등 프로그램 설정. `common/AppConstants.py`가 읽는다. 환경별 값이므로 공유·수정 시 내용을 먼저 확인한다. |
| `업무용_Python/COA.py` | API 수주 데이터와 생산계획을 활용하는 COA 엑셀 생성·처리 프로그램. |
| `업무용_Python/COAStock.py` | 생산계획과 재고를 활용하는 COA 재고 관련 프로그램. `COA.py`의 일부 기능도 사용한다. |
| `업무용_Python/CoreFluxWorkOrder.py` | 구매발주 자료에서 CORE 부품 작업지시와 다음 근무일 도포 작업지시를 만든다. 웹 시제품에서도 관련 함수를 사용한다. |
| `업무용_Python/ProductionPlanSplitter.py` | 생산계획 자료를 분리·가공하는 프로그램. `plan/ExtractPlan.py`의 공통 함수를 사용한다. |
| `업무용_Python/StockInventoryComparator.py` | 생산계획과 재고 현황을 비교하는 프로그램. |

### 공통 모듈: `업무용_Python/common/`

| 파일 | 역할 |
|---|---|
| `__init__.py` | `common` Python 패키지 표시. |
| `CommonUtils.py` | 파일 선택, 진행 창, 날짜 선택과 품번·공정 정규화 등 여러 GUI에서 사용하는 공통 함수. |
| `AppConstants.py` | 공통 기본값과 `app_config.json` 읽기. 공유 설정 경로와 실행 파일 환경도 고려한다. |
| `ApiClient.py` | COA API 요청·응답, 인증 및 수주·출고 변경 데이터 처리 클라이언트. |
| `WorkCalendar.py` | 근무일 예외를 SQLite에서 관리하고 다음 근무일을 계산한다. DB 기본 위치는 `DB/core_calendar.db`. |

## DB: `업무용_Python/DB/`

| 파일 | 역할 |
|---|---|
| `mes_bom.db` | MES 품목·경로·BOM 등의 SQLite 데이터. |
| `erp_parts.db` | ERP 품목 및 협력사 기준정보 SQLite 데이터. |
| `core_calendar.db` | CORE 관련 근무일·휴일 예외 SQLite 데이터. |
| `mes_schema.sql` | MES DB 테이블·인덱스 등 스키마 정의. `MESDbManager.py`가 사용한다. |
| `MESDbManager.py` | MES DB 생성·조회·갱신과 ERP·협력사 관리 GUI/CLI. |
| `ERPDbUpdater.py` | ERP 엑셀 자료로 품목 DB를 갱신하는 GUI/CLI. |
| `ERPPartsDb.py` | ERP 품목 DB 읽기·갱신, 품번 정규화와 조회 함수. |
| `SupplierDb.py` | 대표 협력사 기준정보와 SQLite 백업 처리. |
| `SqlitePaths.py` | Windows UNC 경로를 포함한 SQLite 읽기 전용 URI 생성. |
| `WorkCalendarManager.py` | 근무일·휴일 예외를 관리하는 데스크톱 GUI. `common/WorkCalendar.py` 사용. |
| `test_mes_db.py` | MES 스키마와 데이터 갱신 관련 자동 테스트. |
| `test_supplier_db.py` | 협력사 정보와 백업 관련 자동 테스트. |
| `MES_DB_사용법.md` | MES DB 관리 기능과 사용법. |
| `기준정보_DB_관리_사용법.md` | ERP·협력사 기준정보 관리와 공유 DB 사용법. |
| `README.md` | DB 폴더의 간단한 구성 안내. |
| `db_backups/` | DB 갱신 전 보관된 백업. 데이터이므로 임의 삭제하거나 덮어쓰지 않는다. |

DB 파일을 새 위치로 옮기거나 합치기 전에는 사용하는 GUI, 웹 앱, 저장된 DB 경로와 공유 서버의 경로를 확인한다. `BOM/BOM.py`에는 공유 서버 DB 경로가 별도로 지정돼 있다. `coa-api`의 Firebird는 이 SQLite 파일들과 별개다.

## BOM: `업무용_Python/BOM/`

| 파일 | 역할 |
|---|---|
| `BOM.py` | BOM 및 MES 기준정보를 활용해 BOM 엑셀 결과를 생성하는 프로그램. |
| `BomComparator.py` | PDM BOM과 취탈리스트를 비교하는 GUI. |
| `BomUploadCommon.py` | BOM 업로드용 행·품번·단위 등 ERP/MES에서 공유하는 처리 함수. |
| `ChangeListParser.py` | 취탈리스트 엑셀을 읽고 변경 품목 정보를 파싱한다. |
| `PdmBomParser.py` | PDM BOM 엑셀을 읽고 품목·계층을 파싱한다. |

### ERP: `업무용_Python/BOM/ERP/`

| 파일 | 역할 |
|---|---|
| `ERPComparatorChangeList.py` | 취탈리스트와 ERP 기준 품목을 비교하고 BOM 업로드 자료를 만든다. |
| `ERPComparatorPDM.py` | PDM BOM과 ERP 기준정보를 비교하고 업로드 자료를 만든다. |
| `ERPMESBomComparator.py` | ERP BOM과 MES BOM을 비교한다. |
| `ERPSpecNormalizer.py` | ERP 품목 규격을 정규화한다. MES 규격 도구에서도 일부 규칙을 사용한다. |

### MES: `업무용_Python/BOM/MES/`

| 파일 | 역할 |
|---|---|
| `MES.py` | 생산계획을 MES 업로드용으로 가공하는 프로그램. `plan/ExtractPlan.py` 사용. |
| `MESBomEditor.py` | MES BOM 편집 GUI. 모델·조회·저장 모듈을 호출한다. |
| `MESBomEditor.cmd` | 해당 폴더에서 Python MES BOM 편집기를 실행하는 Windows 배치 파일. |
| `MESBomModel.py` | BOM 편집 모델, 트리·업로드 행 생성, 엑셀 출력과 백업 관련 핵심 로직. |
| `MESBomExport.py` | 편집 결과의 MES 및 ERP 엑셀 출력 조정. |
| `MESBomLookup.py` | 기존 MES BOM 검색·트리 조회와 조회 결과 출력. |
| `MESChangeSource.py` | 취탈리스트를 편집 모델의 입력으로 변환한다. |
| `MESSidePlateCheck.py` | SIDE PLATE 두께와 관련 원자재를 검토한다. |
| `MESSpecNormalizer.py` | MES 품목 규격을 정규화한다. ERP 정규화 규칙 일부를 사용한다. |
| `MESSpecToERP.py` | MES 규격 정보를 ERP 형식으로 변환하는 도구. |
| `MESUserSettings.py` | MES 편집기의 사용자별 DB 경로 설정을 Windows 레지스트리에 저장·조회한다. |
| `MES_BOM_편집기_사용법.md` | 편집기의 기능과 작업 방법. |
| `test_mes_bom_builder.py` | BOM 생성·편집·출력 핵심 로직 테스트. |
| `test_mes_bom_lookup.py` | BOM 조회와 조회 결과 출력 테스트. |
| `test_mes_reference.py` | MES 기준정보, 참조와 편집 동작 테스트. |
| `test_mes_side_plate.py` | SIDE PLATE 두께 확인 테스트. |
| `test_mes_user_settings.py` | DB 경로 사용자 설정 테스트. |

## 생산계획 및 MRP

### `업무용_Python/plan/`

| 파일 | 역할 |
|---|---|
| `ExtractPlan.py` | 생산계획 엑셀 읽기·날짜·공정·품번별 추출 및 업로드 자료 생성의 공통 기능과 실행 도구. 여러 프로그램에서 가져온다. |
| `extract_plan_tubes.py` | 생산계획에서 헤더·튜브 소요량을 추출하는 도구. |
| `OrderZoneMarker.py` | 생산계획에 수주 구간을 표시하는 도구. |
| `ShipmentChanges.py` | COA API 출고 변경을 받아 기존 출고 엑셀에 기록하고 처리 상태를 알린다. Excel COM 방식에는 Excel과 `pywin32`가 필요하다. |
| `test_shipment_changes.py` | 출고 변경 적용·감사 내역 테스트. 일부는 Excel COM이 필요하다. |
| `watching.py` | 선택한 엑셀 파일을 감시하고 생산계획 변경 이력을 남긴다. |
| `worksheet2.py` | 생산계획을 기간별 MES 작업지시 업로드 엑셀로 변환하는 GUI. |

### `업무용_Python/MRP/`

| 파일 | 역할 |
|---|---|
| `mrp.py` | 생산계획과 실적을 이용한 MRP 결과 생성 프로그램. |
| `mrp_ver1.py` | MRP 이전 버전. 현재 버전과 계산·입력 차이가 있을 수 있다. |
| `mrp_ver2.py` | MRP의 다른 버전. 생산계획 추출 기능을 사용한다. |
| `quanity.py` | 엑셀에서 수량·공정 정보를 추출하는 스크립트. 파일명 철자 자체가 현재 이름이다. |

## Python 근태: `업무용_Python/근태/`

| 파일 | 역할 |
|---|---|
| `AttendanceApp.py` | Python 근태확인표 GUI. |
| `AttendanceExtract.py` | 원본 근태 자료 읽기와 추출. |
| `AttendanceReview.py` | 기간·직원별 근태 확인용 데이터 준비. |
| `AttendanceTeams.py` | 작업반 설정 읽기와 직원 그룹화. |
| `AttendanceWorkbook.py` | Python `openpyxl` 기반 근태 확인 엑셀 생성. |
| `AttendanceWorkbook.mjs` | JSON 입력을 받아 확인 엑셀과 선택적 미리보기를 만드는 별도 Node.js 스크립트. |
| `BuildAttendance.py` | PyInstaller 근태 앱 빌드 실행 도우미. |
| `근태확인표.cmd` | Python 근태 GUI 실행 배치 파일. |

## 생산관리 웹: `production_web/`

| 파일 | 역할 |
|---|---|
| `app.py` | FastAPI 진입점. 근무일, 공정별 계획, MES 작지 비교·상태 기록, 실적과 작업지시 생성 API 및 정적 파일을 제공한다. |
| `actuals.py` | 실적 가져오기·계획 버전·배분·비교 기록의 SQLite 처리. |
| `static/index.html` | 웹 화면 구조. |
| `static/style.css` | 웹 화면 스타일. |
| `static/app.js` | 웹 화면 상호작용과 API 호출. |
| `requirements.txt` | 웹 시제품의 Python 의존성. |
| `test_smoke.py` | 웹 시제품의 기본 동작 테스트. |
| `test_actual_allocation.py` | 실적 정리·기간 교체·배분 관련 테스트. |
| `test_comparison_web.py` | 웹 작업지시 비교 상태 저장과 공정별 계획 버전 분리 테스트. |
| `시작.cmd` | 로컬 웹 서버 실행 배치 파일. |
| `README.md` | 실행 방법과 현재 시제품의 운영 범위. |

현재 웹 앱은 `common/WorkCalendar.py`, `CoreFluxWorkOrder.py`, `DB/core_calendar.db`를 공유한다. 로그인·권한·동시 수정 제어가 없는 로컬 시제품이라는 현재 제약을 유지해 이해한다.

## COA API: `coa-api/`

| 파일 | 역할 |
|---|---|
| `app.js` | Express 서버 생성, 미들웨어·라우트 연결 및 서버 시작. |
| `config/index.js` | 환경 변수 기반 서버·DB·저장 경로 설정. |
| `config/database.js` | Firebird 연결 및 쿼리 실행. |
| `routes/orders.js` | 수주 API 경로. |
| `routes/shipments.js` | 출고·변경사항·처리 확인 API 경로. |
| `repositories/orderRepository.js` | 수주 데이터 DB 조회. |
| `repositories/shipmentRepository.js` | 출고 데이터 DB 조회. |
| `repositories/bomRepository.js` | BOM 관련 DB 조회. |
| `services/dateService.js` | 한국 시간 기준 날짜 처리. |
| `services/snapshotService.js` | 출고 스냅샷 저장·조회. |
| `services/shipmentChangeService.js` | 출고 스냅샷을 비교해 변경사항을 만든다. |
| `services/changeJournalService.js` | 변경 이벤트 기록과 관리. |
| `services/acknowledgementService.js` | 소비자별 변경사항 처리 완료 이력. |
| `middleware/auth.js` | API 인증. |
| `middleware/errorHandler.js` | API 오류 처리. |
| `export-boms.js` | Firebird BOM 관련 데이터 내보내기 스크립트. |
| `test/*.test.js` | 날짜·스냅샷·변경 비교·처리 확인 서비스 자동 테스트. |
| `.env.example` | 환경 설정 예시. 실제 인증값은 별도 환경에 둔다. |
| `package.json`, `package-lock.json` | Node.js 의존성·실행 명령 및 의존성 고정. |
| `README.md` | API 실행, 변경 이력·스냅샷 운영 방법. |

## JavaScript 근태 앱: `attendance-app/`

| 파일 | 역할 |
|---|---|
| `src/main.js` | Electron 메인 프로세스, 창·파일 대화상자와 IPC. |
| `src/preload.js` | 화면에서 안전하게 사용할 IPC 인터페이스. |
| `src/renderer.js` | 근태 화면 버튼과 사용자 상호작용. |
| `src/index.html` | 화면 구조. |
| `src/styles.css` | 화면 스타일. |
| `src/rules.js` | 출퇴근, 점심, 연장 인정 등 근태 계산 기준. |
| `src/core.js` | 화면·엑셀과 독립적인 근태 계산. |
| `src/excel.js` | 입력 엑셀 읽기와 확인표 엑셀 생성. |
| `src/worker.js` | 엑셀 처리 작업을 워커 스레드에서 실행. |
| `scripts/start.js` | 개발용 앱 시작 스크립트. |
| `scripts/smoke.js` | 앱 기본 동작 확인 스크립트. |
| `test/core.test.js`, `test/excel.test.js` | 근태 계산 및 엑셀 처리 자동 테스트. |
| `작업반설정.txt` | 직원·작업반 설정 데이터. |
| `package.json`, `package-lock.json` | Electron 앱 실행·테스트·빌드 설정과 의존성 고정. |
| `README.md`, `처음시작하기.md` | 개발·사용·배포 방법. |
| `AGENTS.md` | 이 앱 폴더에서 작업할 때 추가로 확인할 지침. |

## 빌드 파일과 기타 자료

- 각 Python 프로그램 옆의 `*.spec`은 PyInstaller 실행 파일 빌드 설정이다. 같은 이름의 `.py`가 주 진입점인 경우가 대부분이며, 파일을 옮기면 `pathex`, 데이터 파일 경로와 빌드 작업 위치를 함께 확인한다. `BomProcessEditor.spec`, `oconsole.spec`, `PurchaseOrderToWorkOrder.spec`은 현재 같은 위치에 이름이 대응하는 `.py`가 보이지 않으므로 용도를 재확인한다.
- `단일파일 버전/BomComparator_단일파일.py`, `BomComparator_단일파일(26.06.16).py`: BOM 비교기의 독립형·버전별 소스. `BomComparator_단일파일.spec`은 해당 독립형 빌드 설정이다.
- 루트의 `*.xlsx`는 생산계획·작업지시·재고·출고 등 실제 입력이나 결과일 수 있다. 소스 파일이 아니며 내용을 임의로 지우거나 바꾸지 않는다.
- 루트 `json 확인 명령어.txt`는 JSON 확인용 명령 메모, `폴더_안내.md`는 간략한 폴더 안내다.
- `node_modules/`, `.local-python/`, `.deps/`, `__pycache__/` 등은 외부 의존성이나 캐시다. 동작 확인 없이 소스처럼 수정하거나 삭제하지 않는다.

## 변경·검증 시 참고

- Python 공통 모듈은 주로 `from common...`으로 가져오고, BOM·DB 모듈은 각 실행 파일에서 검색 경로를 설정한다. 프로그램 위치를 바꿀 때 직접 실행과 `.spec`을 함께 확인한다.
- 기존 테스트는 MES 81개와 DB 34개가 실행된 이력이 있다. 예: `python -m unittest discover -s 업무용_Python/DB -p 'test_*.py'`, `python -m unittest discover -s 업무용_Python/BOM/MES -p 'test_*.py'`. 환경에 따라 `.local-python` 접근 권한이 필요하다.
- MRP 등 일부 Python 프로그램은 `pandas`, 엑셀 도구는 `openpyxl` 등이 필요하다. COA API는 Node.js와 Firebird 접속 설정, JavaScript 근태 앱은 Node.js/Electron 환경이 필요하다.
- `dist`의 EXE는 소스를 수정해도 바뀌지 않는다. 배포할 때는 해당 프로그램의 빌드 설정과 실행 결과를 별도로 확인한다.
