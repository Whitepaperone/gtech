"""실적 원본과 검토 후 확정한 배분 내역을 별도로 보관한다."""
import hashlib
import json
import math
import sqlite3
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from openpyxl import load_workbook

DB_PATH = Path(__file__).resolve().parent.parent / '업무용_Python' / 'DB' / 'production_actuals.db'
ALLOCATION_ENABLED = False


def parse_actuals(content):
    wb = load_workbook(BytesIO(content), read_only=True, data_only=True)
    try:
        ws = wb.active
        header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
        names = [str(x or '').strip().replace(' ', '') for x in header]
        def col(*keys):
            found = [i for i, name in enumerate(names) if name in keys]
            if len(found) != 1:
                raise ValueError(f'첫 행에서 {keys[0]} 열을 정확히 하나 찾을 수 없습니다.')
            return found[0]
        part, qty, day_col = col('품번', '품목코드'), col('실적수량', '실적량'), col('생산일')
        process = next((i for i, name in enumerate(names) if name in ('공정', '공정명')), None)
        workcenter = next((i for i, name in enumerate(names) if name == '작업장명'), None)
        team = next((i for i, name in enumerate(names) if name == '작업반명'), None)
        rows = []
        for number, values in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
            if not any(x is not None for x in values):
                continue
            if number == 2 and values[part] is None and values[day_col] is None and values[qty] is None:
                continue
            if any(str(x or '').strip() in ('합계', '총계') for x in values) and values[part] is None and values[day_col] is None:
                continue
            raw_part = values[part] if part < len(values) else None
            raw_qty = values[qty] if qty < len(values) else None
            if not isinstance(raw_part, str) or not raw_part.strip():
                raise ValueError(f'{number}행 품번이 비어 있거나 텍스트가 아닙니다.')
            raw_day = values[day_col] if day_col < len(values) else None
            if isinstance(raw_day, datetime):
                raw_day = raw_day.date()
            if isinstance(raw_day, date):
                day = raw_day.isoformat()
            else:
                try:
                    day = date.fromisoformat(str(raw_day).strip()).isoformat()
                except ValueError:
                    raise ValueError(f'{number}행 생산일을 읽을 수 없습니다.') from None
            try:
                quantity = float(str(raw_qty).replace(',', ''))
            except (TypeError, ValueError):
                raise ValueError(f'{number}행 실적수량을 숫자로 읽을 수 없습니다.') from None
            if not math.isfinite(quantity) or quantity <= 0:
                raise ValueError(f'{number}행 실적수량은 0보다 큰 숫자여야 합니다.')
            rows.append({'row': number, 'date': day, 'part': raw_part.strip(), 'quantity': quantity,
                         'process': str(values[process] or '').strip() if process is not None else '',
                         'workcenter': str(values[workcenter] or '').strip() if workcenter is not None else '',
                         'team': str(values[team] or '').strip() if team is not None else ''})
        if not rows:
            raise ValueError('실적 행이 없습니다.')
        return rows
    finally:
        wb.close()


def digest(content):
    return hashlib.sha256(content).hexdigest()


def summarize_actuals(rows):
    """원본 행을 날짜·품번·공정·작업장별로 합산한다. 제외 대상도 보존한다."""
    exclusions = {'BRAZING', 'LEAKTEST', '가열로', '출하-액세사리', 'CORE부품'}
    def normalized(value):
        return ''.join(str(value or '').split()).upper()
    def excluded(process):
        return normalized(process) in {normalized(value) for value in exclusions}
    grouped = {}
    for row in rows:
        key = (row['date'], row['part'], row.get('process', ''), row.get('workcenter', ''))
        group = grouped.setdefault(key, {'date': key[0], 'part': key[1], 'process': key[2], 'workcenter': key[3],
                                         'quantity': 0, 'source_rows': [], 'excluded': excluded(key[2])})
        group['quantity'] += row['quantity']
        group['source_rows'].append(row['row'])
    return sorted(grouped.values(), key=lambda group: (group['date'], group['part'], group['process'], group['workcenter']))


def connect():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(DB_PATH)
    db.execute('PRAGMA foreign_keys=ON')
    db.execute('CREATE TABLE IF NOT EXISTS imports (id INTEGER PRIMARY KEY, file_hash TEXT NOT NULL UNIQUE, filename TEXT NOT NULL, actual_date TEXT NOT NULL, created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP)')
    db.execute('CREATE TABLE IF NOT EXISTS actuals (id INTEGER PRIMARY KEY, import_id INTEGER NOT NULL REFERENCES imports(id), source_row INTEGER NOT NULL, part TEXT NOT NULL, process TEXT NOT NULL, quantity REAL NOT NULL CHECK(quantity > 0))')
    db.execute('CREATE TABLE IF NOT EXISTS plan_versions (id INTEGER PRIMARY KEY, filename TEXT NOT NULL, file_hash TEXT NOT NULL, sheet TEXT NOT NULL, payload TEXT NOT NULL, created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP)')
    db.execute('CREATE TABLE IF NOT EXISTS shared_plan_files (id INTEGER PRIMARY KEY, filename TEXT NOT NULL, file_hash TEXT NOT NULL, views TEXT NOT NULL, normalized TEXT NOT NULL, created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP)')
    db.execute('CREATE TABLE IF NOT EXISTS actual_allocations (id INTEGER PRIMARY KEY, actual_id INTEGER NOT NULL REFERENCES actuals(id), plan_version_id INTEGER NOT NULL REFERENCES plan_versions(id), plan_row INTEGER NOT NULL, kind TEXT NOT NULL, target_date TEXT NOT NULL, quantity REAL NOT NULL CHECK(quantity > 0))')
    db.execute('CREATE TABLE IF NOT EXISTS comparison_runs (id INTEGER PRIMARY KEY, plan_file TEXT NOT NULL, mes_file TEXT NOT NULL, base_date TEXT NOT NULL, created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP)')
    db.execute("CREATE TABLE IF NOT EXISTS comparison_items (id INTEGER PRIMARY KEY, run_id INTEGER NOT NULL REFERENCES comparison_runs(id), payload TEXT NOT NULL, status TEXT NOT NULL DEFAULT '확인 전', note TEXT NOT NULL DEFAULT '')")
    db.execute("CREATE TABLE IF NOT EXISTS comparison_exclusions (fingerprint TEXT PRIMARY KEY, payload TEXT NOT NULL, created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP)")
    columns = {row[1] for row in db.execute('PRAGMA table_info(actuals)')}
    for name in ('actual_date', 'workcenter', 'team'):
        if name not in columns:
            db.execute(f"ALTER TABLE actuals ADD COLUMN {name} TEXT NOT NULL DEFAULT ''")
    db.execute("UPDATE actuals SET actual_date=(SELECT i.actual_date FROM imports i WHERE i.id=actuals.import_id) WHERE actual_date='' AND EXISTS (SELECT 1 FROM imports i WHERE i.id=actuals.import_id AND i.actual_date<>'')")
    if 'active' not in columns:
        db.execute('ALTER TABLE actuals ADD COLUMN active INTEGER NOT NULL DEFAULT 1 CHECK(active IN (0,1))')
    import_columns = {row[1] for row in db.execute('PRAGMA table_info(imports)')}
    for name in ('scope_start', 'scope_end'):
        if name not in import_columns:
            db.execute(f"ALTER TABLE imports ADD COLUMN {name} TEXT NOT NULL DEFAULT ''")
    db.commit()
    return db


def save_plan(filename, file_hash, payload):
    if not payload.get('rows'):
        raise ValueError('추출된 계획 행이 없어 저장하지 않았습니다. 파일과 추출 설정을 확인하세요.')
    db = connect()
    try:
        with db:
            cursor = db.execute('INSERT INTO plan_versions(filename,file_hash,sheet,payload) VALUES (?,?,?,?)',
                                (Path(filename).name, file_hash, payload['sheet'], json.dumps(payload, ensure_ascii=False, allow_nan=False)))
            return cursor.lastrowid
    finally:
        db.close()


def latest_plan(kind='CORE'):
    db = connect()
    try:
        row = db.execute("SELECT id, filename, created_at, payload FROM plan_versions WHERE COALESCE(json_extract(payload,'$.plan_kind'),'CORE')=? ORDER BY id DESC LIMIT 1", (kind,)).fetchone()
        if not row:
            return None
        plan = json.loads(row[3])
        plan['version'] = {'id': row[0], 'filename': row[1], 'created_at': row[2]}
        return plan
    finally:
        db.close()


def latest_saved_day(db):
    row = db.execute("SELECT MAX(COALESCE(NULLIF(a.actual_date,''), NULLIF(i.actual_date,''))) FROM actuals a JOIN imports i ON i.id=a.import_id WHERE a.active=1").fetchone()
    return row[0] if row else None


def validate_new_dates(db, rows):
    latest = latest_saved_day(db)
    earliest = min(r['date'] for r in rows)
    if latest and earliest <= latest:
        raise ValueError(f'기존에 저장된 마지막 생산일은 {latest}입니다. 그 다음 날 이후의 실적만 올려주세요. 선택한 파일의 첫 생산일: {earliest}')
    return latest


def validate_scope(rows, scope_start, scope_end):
    try:
        start, end = date.fromisoformat(scope_start), date.fromisoformat(scope_end)
    except (ValueError, TypeError):
        raise ValueError('파일을 내려받을 때 선택한 조회 기간을 입력하세요.') from None
    if start > end:
        raise ValueError('조회 시작일이 종료일보다 늦습니다.')
    outside = [row for row in rows if not scope_start <= row['date'] <= scope_end]
    if outside:
        raise ValueError(f"{outside[0]['row']}행의 생산일 {outside[0]['date']}이 입력한 조회 기간 밖입니다.")


def replacement_stats(db, start, end):
    row = db.execute("SELECT COUNT(*),COALESCE(SUM(quantity),0) FROM actuals WHERE active=1 AND actual_date BETWEEN ? AND ?", (start, end)).fetchone()
    allocated = db.execute("SELECT COUNT(*) FROM actual_allocations x JOIN actuals a ON a.id=x.actual_id WHERE a.active=1 AND a.actual_date BETWEEN ? AND ?", (start, end)).fetchone()[0]
    revision = db.execute('SELECT COALESCE(MAX(id),0) FROM imports').fetchone()[0]
    return {'rows': row[0], 'quantity': row[1], 'allocations': allocated, 'revision': revision}


def compare_scope(db, rows, start, end):
    old = [{'row': row, 'date': day, 'part': part, 'process': process, 'workcenter': workcenter, 'quantity': quantity}
           for row, day, part, process, workcenter, quantity in db.execute('SELECT source_row,actual_date,part,process,workcenter,quantity FROM actuals WHERE active=1 AND actual_date BETWEEN ? AND ?', (start, end))]
    def indexed(items):
        return {(r['date'], r['part'], r['process'], r['workcenter']): r for r in summarize_actuals(items)}
    previous, incoming = indexed(old), indexed(rows)
    changes = []
    for key in sorted(previous.keys() | incoming.keys()):
        before = previous.get(key, {}).get('quantity', 0)
        after = incoming.get(key, {}).get('quantity', 0)
        if before != after:
            changes.append({'date': key[0], 'part': key[1], 'process': key[2], 'workcenter': key[3], 'before': before, 'after': after, 'difference': after-before})
    return changes


def allocation_proposal(db, rows, scope_start=None, scope_end=None):
    """CORE조립 실적만 동일 CORE 품번에 추천. 나머지는 미배분으로 둔다."""
    latest = db.execute("SELECT id,filename,payload FROM plan_versions WHERE COALESCE(json_extract(payload,'$.plan_kind'),'CORE')='CORE' ORDER BY id DESC LIMIT 1").fetchone()
    if not latest:
        return {'plan': None, 'allocations': [], 'unallocated': len(rows)}
    plan_id, filename, payload = latest
    plan = json.loads(payload)
    used = {}
    for row, kind, target, quantity in db.execute("SELECT x.plan_row,x.kind,x.target_date,SUM(x.quantity) FROM actual_allocations x JOIN actuals a ON a.id=x.actual_id WHERE x.plan_version_id=? AND a.active=1 AND (? IS NULL OR a.actual_date NOT BETWEEN ? AND ?) GROUP BY x.plan_row,x.kind,x.target_date", (plan_id, scope_start, scope_start, scope_end)):
        used[(row, kind, target)] = quantity
    by_part = {}
    def norm(value):
        return str(value or '').upper().replace(' ', '').replace('_', '')
    for row in plan.get('rows', []):
        if row.get('core'):
            by_part.setdefault(norm(row['core']), []).append(row)
    proposals = []
    unallocated = 0
    for source in sorted(rows, key=lambda r: (r['date'], r['row'])):
        remaining = source['quantity']
        if norm(source.get('workcenter')) != 'CORE조립':
            unallocated += 1
            continue
        actual_day = date.fromisoformat(source['date'])
        candidates = by_part.get(norm(source['part']), [])
        slots = []
        for row in candidates:
            values = row.get('values', {})
            shortages = values.get('미달', {})
            available_dates = [d for d in shortages if d <= source['date']]
            if available_dates:
                baseline = max(available_dates)
                shortage = max(0, float(shortages[baseline]))
                used_shortage = sum(q for (r, kind, _), q in used.items() if r == row['source_row'] and kind == '미달')
                if shortage > used_shortage:
                    slots.append((0, 0, baseline, row, shortage - used_shortage, '미달'))
            for target, quantity in values.get('계획', {}).items():
                distance = abs((date.fromisoformat(target) - actual_day).days)
                if distance > 2:
                    continue
                already = used.get((row['source_row'], '계획', target), 0)
                recorded = max(0, float(values.get('실적', {}).get(target, 0)))
                capacity = max(0, float(quantity) - recorded - already)
                if capacity:
                    slots.append((1, distance, target, row, capacity, '계획'))
        slots.sort(key=lambda slot: (slot[0], slot[1], slot[2], slot[3]['source_row']))
        for _, _, target, row, capacity, kind in slots:
            amount = min(remaining, capacity)
            if amount <= 0:
                continue
            proposals.append({'source_row': source['row'], 'actual_date': source['date'], 'part': source['part'],
                              'plan_row': row['source_row'], 'finish': row.get('finish', ''), 'kind': kind,
                              'target_date': target, 'quantity': amount})
            key = (row['source_row'], kind, target)
            used[key] = used.get(key, 0) + amount
            remaining -= amount
            if remaining <= 1e-9:
                break
        if remaining > 1e-9:
            unallocated += 1
    return {'plan': {'id': plan_id, 'filename': filename}, 'allocations': proposals, 'unallocated': unallocated}


def save(content, filename, plan_id=None, accepted=None, selected=None, scope_start=None, scope_end=None, expected_replaced=None):
    rows = parse_actuals(content)
    validate_scope(rows, scope_start, scope_end)
    db = connect()
    try:
        db.execute('BEGIN IMMEDIATE')
        with db:
            replaced = replacement_stats(db, scope_start, scope_end)
            if expected_replaced is not None and replaced != expected_replaced:
                raise ValueError('같은 기간의 저장 내역이 변경되었습니다. 다시 미리보기 해주세요.')
            if not ALLOCATION_ENABLED and replaced['allocations']:
                raise ValueError('이 기간에 기존 실적 배분 이력이 있어 자동 갱신을 중단했습니다. 기존 이력은 그대로 보존됩니다.')
            if not ALLOCATION_ENABLED and (accepted or selected or plan_id):
                raise ValueError('실적 배분 기능은 현재 사용하지 않습니다.')
            proposal = allocation_proposal(db, rows, scope_start, scope_end) if ALLOCATION_ENABLED else {'plan': None, 'allocations': []}
            current_plan_id = proposal['plan']['id'] if proposal['plan'] else None
            if accepted is not None and current_plan_id != plan_id:
                raise ValueError('기준 계획이 변경되었습니다. 실적을 다시 미리보기 해주세요.')
            if accepted is not None and accepted != proposal['allocations']:
                raise ValueError('배분안 또는 기존 내역이 변경되었습니다. 다시 미리보기 해주세요.')
            if accepted is not None:
                if not isinstance(selected, list):
                    raise ValueError('선택한 배분 항목이 올바르지 않습니다.')
                selected_rows = []
                seen = set()
                for item in selected:
                    if not isinstance(item, dict):
                        raise ValueError('선택한 배분 항목이 올바르지 않습니다.')
                    index, quantity = item.get('index'), item.get('quantity')
                    if type(index) is not int or index < 0 or index >= len(accepted) or index in seen or type(quantity) not in (int, float) or not math.isfinite(quantity) or quantity <= 0 or quantity > accepted[index]['quantity']:
                        raise ValueError('배분 수량은 추천 수량보다 클 수 없고 0보다 커야 합니다.')
                    seen.add(index)
                    selected_rows.append((index, quantity))
            db.execute('UPDATE actuals SET active=0 WHERE active=1 AND actual_date BETWEEN ? AND ?', (scope_start, scope_end))
            # 기존 스키마의 UNIQUE 제약과 재업로드 이력을 함께 유지한다.
            import_hash = f"{digest(content)}:{replaced['revision'] + 1}"
            cursor = db.execute('INSERT INTO imports(file_hash,filename,actual_date,scope_start,scope_end) VALUES (?,?,?,?,?)', (import_hash, Path(filename).name, '', scope_start, scope_end))
            import_id = cursor.lastrowid
            ids = {}
            for r in rows:
                item = db.execute('INSERT INTO actuals(import_id,source_row,part,process,quantity,actual_date,workcenter,team) VALUES (?,?,?,?,?,?,?,?)',
                                  (import_id, r['row'], r['part'], r['process'], r['quantity'], r['date'], r['workcenter'], r['team']))
                ids[r['row']] = item.lastrowid
            if accepted is not None and proposal['plan']:
                db.executemany('INSERT INTO actual_allocations(actual_id,plan_version_id,plan_row,kind,target_date,quantity) VALUES (?,?,?,?,?,?)',
                               [(ids[accepted[i]['source_row']], plan_id, accepted[i]['plan_row'], accepted[i]['kind'], accepted[i]['target_date'], quantity) for i, quantity in selected_rows])
        return len(rows)
    except sqlite3.IntegrityError as exc:
        raise ValueError('이미 저장한 파일입니다. 중복 업로드를 확인하세요.') from exc
    finally:
        db.close()
