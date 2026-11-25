# DB 폴더 안내

- `mes_bom.db`: MES 품목·경로·BOM 데이터
- `erp_parts.db`: ERP 품목 및 협력사 기준정보
- `core_calendar.db`: CORE 작업 일정 데이터
- `mes_schema.sql`: MES 데이터베이스 스키마
- `MESDbManager.py`, `ERPDbUpdater.py`, `WorkCalendarManager.py`: DB 관리 프로그램
- `ERPPartsDb.py`, `SupplierDb.py`, `SqlitePaths.py`: DB 처리 공통 코드
- `db_backups`: 기존 DB 백업

DB 파일들은 아직 서로 통합하지 않았습니다. 소스 프로그램에서 기본 경로는 이 폴더이며, 이미 배포된 실행 파일의 경로는 재빌드하기 전까지 바뀌지 않습니다. `coa-api`의 Firebird 접속 코드는 해당 서비스 내부에 있습니다.
