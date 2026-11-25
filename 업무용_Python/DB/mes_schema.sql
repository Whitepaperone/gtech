PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS import_runs (
    id INTEGER PRIMARY KEY,
    imported_at TEXT NOT NULL,
    route_file TEXT NOT NULL,
    bom_file TEXT NOT NULL,
    mode TEXT NOT NULL CHECK(mode IN ('partial', 'full')),
    summary_json TEXT NOT NULL
);

-- 파일의 품번은 대소문자/하이픈/선행 0을 그대로 보존한다.
CREATE TABLE IF NOT EXISTS mes_routes (
    parent_code TEXT NOT NULL,
    parent_name TEXT NOT NULL CHECK(trim(parent_name) <> ''),
    route_type TEXT NOT NULL,
    route_code TEXT NOT NULL CHECK(trim(route_code) <> ''),
    receipt_warehouse TEXT NOT NULL,
    use_status TEXT NOT NULL CHECK(use_status = '사용'),
    import_id INTEGER NOT NULL REFERENCES import_runs(id),
    source_sheet TEXT NOT NULL,
    source_row INTEGER NOT NULL,
    PRIMARY KEY(parent_code, route_type, route_code),
    CHECK(trim(parent_code) <> '')
);

-- 제외 정책은 MES 원본을 갱신해도 유지한다. 미사용 원본을 저장하는 테이블이 아니다.
CREATE TABLE IF NOT EXISTS mes_excluded_parts (
    part_code TEXT PRIMARY KEY CHECK(trim(part_code) <> ''),
    reason TEXT NOT NULL DEFAULT '',
    updated_at TEXT NOT NULL
);

-- 한 품번의 대표경로는 하나만 허용한다. 다른 경로유형은 여러 건 가능하다.
CREATE UNIQUE INDEX IF NOT EXISTS idx_mes_routes_representative
    ON mes_routes(parent_code) WHERE route_type = '대표경로';

CREATE TABLE IF NOT EXISTS mes_bom (
    id INTEGER PRIMARY KEY,
    parent_code TEXT NOT NULL CHECK(trim(parent_code) <> ''),
    parent_name TEXT NOT NULL CHECK(trim(parent_name) <> ''),
    route_name TEXT NOT NULL CHECK(trim(route_name) <> ''),
    route_type TEXT NOT NULL,
    route_code TEXT NOT NULL,
    process_order TEXT NOT NULL,
    process_code TEXT NOT NULL CHECK(trim(process_code) <> ''),
    child_sequence TEXT NOT NULL,
    child_code TEXT NOT NULL CHECK(trim(child_code) <> ''),
    child_name TEXT NOT NULL CHECK(trim(child_name) <> ''),
    shared_flag TEXT NOT NULL,
    consumption_qty TEXT NOT NULL,
    consumption_unit TEXT NOT NULL,
    issue_warehouse TEXT NOT NULL,
    main_material_flag TEXT NOT NULL,
    over_issue_ratio TEXT NOT NULL,
    child_type TEXT NOT NULL,
    loss_rate TEXT NOT NULL,
    import_id INTEGER NOT NULL REFERENCES import_runs(id),
    source_sheet TEXT NOT NULL,
    source_row INTEGER NOT NULL,
    FOREIGN KEY(parent_code, route_type, route_code)
        REFERENCES mes_routes(parent_code, route_type, route_code)
        ON DELETE CASCADE ON UPDATE CASCADE,
    CHECK(route_code = route_name)
);
CREATE INDEX IF NOT EXISTS idx_mes_bom_parent ON mes_bom(parent_code, route_name);
CREATE INDEX IF NOT EXISTS idx_mes_bom_child ON mes_bom(child_code);

CREATE TABLE IF NOT EXISTS mes_parts (
    part_code TEXT PRIMARY KEY,
    model_code TEXT,
    revision TEXT,
    revision_order INTEGER,
    option_code TEXT,
    parse_status TEXT NOT NULL CHECK(parse_status IN ('정상', '확인 필요')),
    updated_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_mes_parts_model
    ON mes_parts(model_code, option_code, revision_order);

-- 원본 헤더 값 전체와 경로 연결을 JSON 스냅샷으로 보존한다.
-- 현재 테이블을 삭제해도 이력은 삭제되지 않는다. 빈 BOM도 하나의 버전이다.
CREATE TABLE IF NOT EXISTS mes_bom_versions (
    id INTEGER PRIMARY KEY,
    parent_code TEXT NOT NULL REFERENCES mes_parts(part_code),
    recorded_at TEXT NOT NULL,
    reason TEXT NOT NULL,
    import_id INTEGER REFERENCES import_runs(id),
    routes_json TEXT NOT NULL,
    bom_json TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_mes_bom_versions_parent
    ON mes_bom_versions(parent_code, id DESC);

CREATE TABLE IF NOT EXISTS mes_item_imports (
    id INTEGER PRIMARY KEY,
    imported_at TEXT NOT NULL,
    source_file TEXT NOT NULL,
    summary_json TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS mes_item_master (
    part_code TEXT PRIMARY KEY REFERENCES mes_parts(part_code),
    part_name TEXT NOT NULL,
    item_type TEXT NOT NULL,
    item_category TEXT NOT NULL,
    use_status TEXT NOT NULL CHECK(use_status IN ('사용', '미사용')),
    receipt_warehouse TEXT NOT NULL,
    issue_warehouse TEXT NOT NULL,
    raw_json TEXT NOT NULL,
    import_id INTEGER NOT NULL REFERENCES mes_item_imports(id),
    source_sheet TEXT NOT NULL,
    source_row INTEGER NOT NULL,
    updated_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_mes_item_master_class
    ON mes_item_master(use_status, item_type, item_category);

CREATE TABLE IF NOT EXISTS mes_initial_rows (
    id INTEGER PRIMARY KEY,
    batch_id TEXT NOT NULL,
    kind TEXT NOT NULL,
    source_file TEXT NOT NULL,
    source_sheet TEXT NOT NULL,
    source_row INTEGER NOT NULL,
    raw_json TEXT NOT NULL,
    registered_at TEXT NOT NULL
);

-- MES 사이트 등록 확인 데이터와 분리된 편집/엑셀 백업.
CREATE TABLE IF NOT EXISTS mes_bom_draft_backups (
    id INTEGER PRIMARY KEY,
    saved_at TEXT NOT NULL,
    output_path TEXT NOT NULL,
    source_file TEXT NOT NULL,
    reference_part TEXT NOT NULL,
    project_json TEXT NOT NULL,
    routes_json TEXT NOT NULL,
    bom_json TEXT NOT NULL,
    xlsx_blob BLOB NOT NULL,
    sha256 TEXT NOT NULL,
    status TEXT NOT NULL,
    items_json TEXT NOT NULL DEFAULT '[]'
);

-- ERPComparator가 만드는 모품목/자품목 관계와 이후 연결할 때 쓰는 기준은
-- mes_bom.parent_code / child_code 이다. MES 원본의 공정별 행은 합산하지 않는다.
