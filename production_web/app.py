"""로컬 생산관리 시제품. 외부에 공개하지 않고 실행한다."""
import base64
import io
import hashlib
import json
import math
import sys
import tempfile
import time
from collections import defaultdict
from contextlib import closing
from datetime import date
from pathlib import Path

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT.parent / '업무용_Python'))
from common.WorkCalendar import connect, read_overrides
from common.CommonUtils import normalize_kind
from CoreFluxWorkOrder import read_orders, make_flux_totals, write_work_order
from plan.ExtractPlan import load_calamine_worksheets, build_mes_date_columns, resolve_part_columns, resolve_sheet_extraction_config, _extract_plan_sheet
from common.LocalPaths import local_path
from common.AppConstants import MES_SHEET_CONFIG, CONFIG, CONFIG_SOURCE, HEADER_DATE_ROW, HEADER_KIND_ROW, DATA_START_ROW, get_plan_extraction_config
from openpyxl.utils import get_column_letter, column_index_from_string
from BOM.MES.MESBomLookup import read_lookup_db, search_parents, bom_tree
from BOM.MES.MES import extract_plan_all, extract_mes, compare_work_orders, compare_sheet_shortages, normalize_part_no
from openpyxl import Workbook
import pandas as pd
import actuals

app = FastAPI(title='생산관리 작업실')
app.mount('/static', StaticFiles(directory=ROOT / 'static'), name='static')


@app.middleware('http')
async def refresh_static_files(request, call_next):
    response = await call_next(request)
    if request.url.path == '/' or request.url.path.startswith('/static/'):
        response.headers['Cache-Control'] = 'no-store'
    return response


@app.post('/api/shared-plans')
async def register_shared_plan(file: UploadFile = File(...)):
    suffix = Path(file.filename or '').suffix.lower()
    if suffix not in ('.xlsx', '.xlsm'):
        raise HTTPException(400, '생산계획은 xlsx 또는 xlsm 파일이어야 합니다.')
    content = await file.read(30 * 1024 * 1024 + 1)
    if len(content) > 30 * 1024 * 1024:
        raise HTTPException(400, '생산계획 파일은 30MB 이하여야 합니다.')
    try:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / ('plan' + suffix); path.write_bytes(content)
            plan = extract_plan_all(str(path), use_calamine=True)
        if plan.empty:
            raise ValueError('추출된 생산계획이 없습니다. 시트와 추출 설정을 확인하세요.')
        normalized = plan.to_json(orient='records', date_format='iso', force_ascii=False)
        views = {}
        for kind in ('CORE', 'TANK', '완성'):
            views[kind] = await core_plan(file=UploadFile(file=io.BytesIO(content), filename=file.filename), save=False, plan_kind=kind)
        with closing(actuals.connect()) as db, db:
            plan_id = db.execute('INSERT INTO shared_plan_files(filename,file_hash,views,normalized) VALUES (?,?,?,?)', (Path(file.filename).name, actuals.digest(content), json.dumps(views, ensure_ascii=False, allow_nan=False), normalized)).lastrowid
        return {'id': plan_id, 'filename': Path(file.filename).name, 'rows': len(plan)}
    except HTTPException:
        raise
    except (ValueError, RuntimeError) as exc:
        raise HTTPException(400, str(exc)) from exc
    except Exception as exc:
        raise HTTPException(400, '생산계획 파일을 읽지 못했습니다. 시트와 형식을 확인해 주세요.') from exc


@app.get('/api/shared-plans')
def shared_plans():
    with closing(actuals.connect()) as db:
        rows = db.execute('SELECT id,filename,created_at FROM shared_plan_files ORDER BY id DESC').fetchall()
    return [{'id': row[0], 'filename': row[1], 'created_at': row[2]} for row in rows]


@app.post('/api/comparisons')
async def compare_upload(mes_file: UploadFile = File(...), base_date: date = Form(...), plan_file: UploadFile | None = File(None), plan_id: int | None = Form(None)):
    uploads = []
    if plan_file is None and plan_id is None:
        raise HTTPException(400, '저장된 생산계획을 선택해 주세요.')
    for file in ([plan_file] if plan_file is not None else []) + [mes_file]:
        suffix = Path(file.filename or '').suffix.lower()
        if suffix not in ('.xlsx', '.xlsm'):
            raise HTTPException(400, '생산계획과 MES 작업지시는 xlsx 또는 xlsm 파일이어야 합니다.')
        content = await file.read(30 * 1024 * 1024 + 1)
        if len(content) > 30 * 1024 * 1024:
            raise HTTPException(400, '각 파일은 30MB 이하여야 합니다.')
        uploads.append((suffix, content))
    try:
        with tempfile.TemporaryDirectory() as tmp:
            mes_path = Path(tmp) / ('mes' + uploads[-1][0]); mes_path.write_bytes(uploads[-1][1])
            if plan_file is not None:
                plan_path = Path(tmp) / ('plan' + uploads[0][0]); plan_path.write_bytes(uploads[0][1])
                plan = extract_plan_all(str(plan_path), use_calamine=True); plan_filename = Path(plan_file.filename).name
            else:
                with closing(actuals.connect()) as db:
                    saved = db.execute('SELECT filename,normalized FROM shared_plan_files WHERE id=?', (plan_id,)).fetchone()
                if not saved:
                    raise HTTPException(404, '저장된 생산계획을 찾을 수 없습니다.')
                plan = pd.DataFrame(json.loads(saved[1])); plan_filename = f'{saved[0]} (공통계획 #{plan_id})'
            mes = extract_mes(str(mes_path))
            if plan.empty:
                raise ValueError('추출된 생산계획이 없습니다. 시트와 추출 설정을 확인하세요.')
            result = compare_work_orders(plan, mes, today=base_date)
        records = json.loads(result.to_json(orient='records', date_format='iso', force_ascii=False))
        plan_dates = pd.to_datetime(plan['날짜'], errors='coerce').dt.normalize()
        shortage_parts = set(plan.loc[(plan['구분'].fillna('').astype(str).str.strip() == '미달') & (plan_dates == pd.Timestamp(base_date)), '품번'].apply(normalize_part_no))
        mes_dates = pd.to_datetime(mes['날짜'], errors='coerce').dropna() if not mes.empty else pd.Series(dtype='datetime64[ns]')
        mes_first = mes_dates.min().strftime('%Y-%m-%d') if not mes_dates.empty else None
        mes_last = mes_dates.max().strftime('%Y-%m-%d') if not mes_dates.empty else None
        plan_keys = plan[plan['구분'].fillna('').astype(str).str.strip() == '계획'].copy()
        plan_keys['품번'] = plan_keys['품번'].apply(normalize_part_no)
        plan_keys['날짜'] = pd.to_datetime(plan_keys['날짜'], errors='coerce').dt.strftime('%Y-%m-%d')
        routes = defaultdict(set)
        for row in plan_keys.to_dict('records'):
            routes[(row['품번'], row['날짜'])].add(tuple('' if pd.isna(row.get(k)) else str(row.get(k)).strip() for k in ('작업장명', '작업반명')))
        for record in records:
            record['기준일미달있음'] = record['품번'] in shortage_parts
            record['MES파일최초일'] = mes_first
            record['MES파일최종일'] = mes_last
            key = (record['품번'], str(record.get('날짜') or '')[:10])
            choices = routes.get(key, set())
            record['작업장반확인'] = len(choices) == 1 and all(next(iter(choices)))
        with closing(actuals.connect()) as db, db:
            run = db.execute('INSERT INTO comparison_runs(plan_file,mes_file,base_date) VALUES (?,?,?)', (plan_filename, Path(mes_file.filename).name, base_date.isoformat())).lastrowid
            db.executemany('INSERT INTO comparison_items(run_id,payload) VALUES (?,?)', [(run, json.dumps(r, ensure_ascii=False)) for r in records])
        return {'run_id': run, 'count': len(records)}
    except HTTPException:
        raise
    except (ValueError, RuntimeError) as exc:
        raise HTTPException(400, str(exc)) from exc
    except Exception as exc:
        raise HTTPException(400, '비교할 수 없습니다. MES 파일의 Sheet 시트와 필수 열을 확인해 주세요.') from exc


@app.get('/api/comparisons/latest')
def comparison_latest():
    with closing(actuals.connect()) as db:
        run = db.execute('SELECT id,plan_file,mes_file,base_date,created_at FROM comparison_runs ORDER BY id DESC LIMIT 1').fetchone()
        if not run:
            raise HTTPException(404, '저장된 비교 결과가 없습니다.')
        rows = db.execute('SELECT id,payload,status,note FROM comparison_items WHERE run_id=? ORDER BY id', (run[0],)).fetchall()
        exclusions = {row[0] for row in db.execute('SELECT fingerprint FROM comparison_exclusions')}
    return {'run': {'id': run[0], 'plan_file': run[1], 'mes_file': run[2], 'base_date': run[3], 'created_at': run[4]},
            'items': [{'id': row[0], 'data': (item := json.loads(row[1])), 'status': row[2], 'note': row[3], 'fingerprint': (fingerprint := comparison_fingerprint(item)), 'excluded': fingerprint in exclusions} for row in rows]}


def comparison_fingerprint(item):
    keys = ('품번', '날짜', '공정', '작업장명', '작업반명', '계획수량', '작업지시수량', 'MES실적수량', '미달수량', '1차판정', '판정', '상세')
    canonical = json.dumps([item.get(key) for key in keys], ensure_ascii=False, separators=(',', ':'))
    return hashlib.sha256(canonical.encode('utf-8')).hexdigest()


@app.get('/api/comparisons/exclusions')
def comparison_exclusions():
    with closing(actuals.connect()) as db:
        rows = db.execute('SELECT fingerprint,payload,created_at FROM comparison_exclusions ORDER BY created_at DESC').fetchall()
    return [{'fingerprint': key, 'data': json.loads(payload), 'created_at': created} for key, payload, created in rows]


@app.put('/api/comparisons/items/{item_id}/exclude')
def comparison_exclude(item_id: int):
    with closing(actuals.connect()) as db, db:
        row = db.execute('SELECT payload FROM comparison_items WHERE id=?', (item_id,)).fetchone()
        if not row:
            raise HTTPException(404, '비교 항목을 찾을 수 없습니다.')
        item = json.loads(row[0]); key = comparison_fingerprint(item)
        db.execute('INSERT OR IGNORE INTO comparison_exclusions(fingerprint,payload) VALUES (?,?)', (key, row[0]))
    return {'fingerprint': key}


@app.delete('/api/comparisons/exclusions/{fingerprint}')
def comparison_restore(fingerprint: str):
    with closing(actuals.connect()) as db, db:
        cur = db.execute('DELETE FROM comparison_exclusions WHERE fingerprint=?', (fingerprint,))
        if not cur.rowcount:
            raise HTTPException(404, '제외 항목을 찾을 수 없습니다.')
    return {'ok': True}


@app.delete('/api/comparisons/items/{item_id}/exclusion')
def comparison_restore_item(item_id: int):
    with closing(actuals.connect()) as db, db:
        row = db.execute('SELECT payload FROM comparison_items WHERE id=?', (item_id,)).fetchone()
        if not row:
            raise HTTPException(404, '비교 항목을 찾을 수 없습니다.')
        fingerprint = comparison_fingerprint(json.loads(row[0]))
        db.execute('DELETE FROM comparison_exclusions WHERE fingerprint=?', (fingerprint,))
    return {'ok': True, 'fingerprint': fingerprint}


class ComparisonStatus(BaseModel):
    status: str
    note: str = Field(default='', max_length=300)


class ComparisonExport(BaseModel):
    run_id: int
    item_ids: list[int] = Field(min_length=1, max_length=10000)


@app.post('/api/comparisons/export')
def comparison_export(selection: ComparisonExport):
    ids = list(dict.fromkeys(selection.item_ids))
    with closing(actuals.connect()) as db:
        rows = db.execute('SELECT id,payload FROM comparison_items WHERE run_id=?', (selection.run_id,)).fetchall()
        exclusions = {row[0] for row in db.execute('SELECT fingerprint FROM comparison_exclusions')}
    items = {row[0]: json.loads(row[1]) for row in rows}
    if any(item_id not in items for item_id in ids):
        raise HTTPException(400, '비교 결과에 없는 항목이 있습니다. 다시 비교해 주세요.')
    groups = defaultdict(float)
    for item_id in ids:
        item = items[item_id]
        try:
            qty = float(item.get('계획수량', 0))
            day = date.fromisoformat(str(item.get('날짜', ''))[:10])
        except (ValueError, TypeError):
            raise HTTPException(400, '날짜 또는 수량을 확인할 수 없습니다.')
        if (comparison_fingerprint(item) in exclusions or item.get('판정') != '작업지시없음' or not item.get('작업장반확인') or
                float(item.get('MES실적수량') or 0) != 0 or float(item.get('작업지시수량') or 0) != 0 or
                not math.isfinite(qty) or not qty > 0 or not all(str(item.get(k) or '').strip() for k in ('품번', '작업장명', '작업반명'))):
            raise HTTPException(400, '신규 작업지시로 안전하게 확인할 수 없는 항목이 포함되어 있습니다. 다시 비교해 주세요.')
        groups[(item['품번'], item['작업장명'], item['작업반명'], day)] += qty
    days = sorted({key[3] for key in groups})
    workbook = Workbook(); sheet = workbook.active; sheet.title = '작업지시'
    sheet.append(['품번', '작업장', '작업반명', *days])
    for cell in list(sheet.rows)[0][3:]: cell.number_format = 'yyyy-mm-dd'
    for part, workshop, team in sorted({key[:3] for key in groups}):
        sheet.append([part, workshop, team, *[groups.get((part, workshop, team, day)) for day in days]])
        for cell in sheet[sheet.max_row][:3]: cell.data_type = 's'
    output = io.BytesIO(); workbook.save(output); output.seek(0)
    return StreamingResponse(output, media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', headers={'Content-Disposition': 'attachment; filename="work_orders.xlsx"'})


@app.put('/api/comparisons/items/{item_id}')
def comparison_status(item_id: int, update: ComparisonStatus):
    if update.status not in ('확인 전', '처리 완료', '보류'):
        raise HTTPException(400, '처리 상태가 올바르지 않습니다.')
    with closing(actuals.connect()) as db, db:
        cur = db.execute('UPDATE comparison_items SET status=?,note=? WHERE id=?', (update.status, update.note.strip(), item_id))
        if cur.rowcount != 1:
            raise HTTPException(404, '비교 항목을 찾을 수 없습니다.')
    return {'ok': True}


@app.post('/api/actuals/preview')
async def actuals_preview(file: UploadFile = File(...), scope_start: date = Form(...), scope_end: date = Form(...)):
    if Path(file.filename or '').suffix.lower() not in ('.xlsx', '.xlsm'):
        raise HTTPException(400, 'xlsx 또는 xlsm 파일을 선택하세요.')
    content = await file.read(30 * 1024 * 1024 + 1)
    if len(content) > 30 * 1024 * 1024:
        raise HTTPException(400, '파일 크기는 30MB 이하여야 합니다.')
    try:
        rows = actuals.parse_actuals(content)
        start, end = scope_start.isoformat(), scope_end.isoformat()
        actuals.validate_scope(rows, start, end)
        with closing(actuals.connect()) as db:
            latest = actuals.latest_saved_day(db)
            replaced = actuals.replacement_stats(db, start, end)
            if not actuals.ALLOCATION_ENABLED and replaced['allocations']:
                raise ValueError('이 기간에 기존 실적 배분 이력이 있어 자동 갱신을 중단했습니다. 기존 이력은 그대로 보존됩니다.')
            changes = actuals.compare_scope(db, rows, start, end)
            proposal = actuals.allocation_proposal(db, rows, start, end) if actuals.ALLOCATION_ENABLED else {'plan': None, 'allocations': [], 'unallocated': len(rows)}
        return {'rows': rows, 'summary': actuals.summarize_actuals(rows), 'changes': changes, 'latest_saved_date': latest, 'proposal': proposal, 'file_hash': actuals.digest(content), 'scope_start': start, 'scope_end': end, 'replaced': replaced}
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    except Exception as exc:
        raise HTTPException(400, '실적 엑셀을 읽지 못했습니다.') from exc


@app.post('/api/actuals')
async def actuals_save(file: UploadFile = File(...), file_hash: str = Form(...), plan_id: int = Form(0), allocations: str = Form(...), selected: str = Form(...), scope_start: date = Form(...), scope_end: date = Form(...), replaced: str = Form(...)):
    if Path(file.filename or '').suffix.lower() not in ('.xlsx', '.xlsm'):
        raise HTTPException(400, 'xlsx 또는 xlsm 파일을 선택하세요.')
    content = await file.read(30 * 1024 * 1024 + 1)
    if len(content) > 30 * 1024 * 1024:
        raise HTTPException(400, '파일 크기는 30MB 이하여야 합니다.')
    try:
        if actuals.digest(content) != file_hash:
            raise ValueError('미리보기 이후 파일이 변경되었습니다. 다시 확인하세요.')
        accepted = json.loads(allocations)
        selected_indices = json.loads(selected)
        if not isinstance(accepted, list):
            raise ValueError('배분안 형식이 올바르지 않습니다.')
        return {'count': actuals.save(content, file.filename, plan_id or None, accepted, selected_indices, scope_start.isoformat(), scope_end.isoformat(), json.loads(replaced)), 'allocated': len(selected_indices)}
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    except Exception as exc:
        raise HTTPException(400, '실적을 저장하지 못했습니다. 파일과 DB를 확인하세요.') from exc


@app.get('/api/actuals')
def actuals_list():
    with closing(actuals.connect()) as db:
        rows = db.execute("SELECT COALESCE(NULLIF(a.actual_date,''),i.actual_date), a.part, a.process, a.quantity, i.filename, a.source_row, a.workcenter, a.team, COALESCE((SELECT SUM(x.quantity) FROM actual_allocations x WHERE x.actual_id=a.id),0) FROM actuals a JOIN imports i ON i.id=a.import_id WHERE a.active=1 ORDER BY 1 DESC, a.id DESC LIMIT 1000").fetchall()
    return [{'date': d, 'part': p, 'process': process, 'quantity': q, 'filename': f, 'row': row, 'workcenter': w, 'team': t, 'allocated': allocated, 'unallocated': max(0, q-allocated)} for d,p,process,q,f,row,w,t,allocated in rows]


@app.get('/api/actuals/allocations')
def actuals_allocations():
    with closing(actuals.connect()) as db:
        rows = db.execute("SELECT a.actual_date,a.part,a.source_row,x.plan_row,x.kind,x.target_date,x.quantity,v.id,v.filename FROM actual_allocations x JOIN actuals a ON a.id=x.actual_id JOIN plan_versions v ON v.id=x.plan_version_id WHERE a.active=1 ORDER BY x.id DESC LIMIT 1000").fetchall()
    return [{'date': d, 'part': p, 'source_row': sr, 'plan_row': pr, 'kind': k, 'target_date': target, 'quantity': q, 'version': v, 'filename': f} for d,p,sr,pr,k,target,q,v,f in rows]


@app.get('/api/actuals/summary')
def actuals_summary():
    with closing(actuals.connect()) as db:
        rows = db.execute('SELECT actual_date,part,process,workcenter,SUM(quantity),COUNT(*) FROM actuals WHERE active=1 GROUP BY actual_date,part,process,workcenter ORDER BY actual_date DESC,part LIMIT 1000').fetchall()
    return [{'date': d, 'part': p, 'process': process, 'workcenter': w, 'quantity': q, 'count': count} for d,p,process,w,q,count in rows]


@app.get('/api/actuals/latest-date')
def actuals_latest_date():
    with closing(actuals.connect()) as db:
        return {'date': actuals.latest_saved_day(db)}

SHARED_DB_DIR = local_path("web_database_dir")
_db_config = CONFIG.get('web_databases', {})
MES_DB_PATH = Path(_db_config.get('mes', str(SHARED_DB_DIR / 'mes_bom.db')))
ERP_DB_PATH = Path(_db_config.get('erp', str(SHARED_DB_DIR / 'erp_parts.db')))


def bom_db():
    path = MES_DB_PATH
    if not path.is_file():
        raise HTTPException(404, f'공유 MES BOM DB에 접근할 수 없습니다. 네트워크와 경로를 확인하세요: {path}')
    try:
        return read_lookup_db(path, include_saved=True)
    except Exception as exc:
        raise HTTPException(500, 'MES BOM DB를 읽지 못했습니다. 파일과 접근 권한을 확인하세요.') from exc


@app.get('/api/bom/search')
def bom_search(q: str = ''):
    query = q.strip()
    if not query:
        raise HTTPException(400, '검색할 품번을 입력하세요.')
    if len(query) > 100:
        raise HTTPException(400, '품번은 100자 이하로 입력하세요.')
    parts = search_parents(bom_db(), query)
    return {'parts': parts[:100], 'total': len(parts)}


@app.get('/api/bom/tree')
def bom_view(part: str = ''):
    part = part.strip()
    if not part or len(part) > 100:
        raise HTTPException(400, '조회할 품번을 선택하세요.')
    db = bom_db()
    if part not in {row['parent_code'] for row in db.get('bom', [])}:
        raise HTTPException(404, '선택한 품번의 BOM을 찾지 못했습니다.')
    return {'part': part, 'tree': bom_tree(db, part), 'source': str(MES_DB_PATH)}


@app.post('/api/core-plan')
async def core_plan(file: UploadFile = File(...), save: bool = Form(False), plan_kind: str = Form('CORE')):
    suffix = Path(file.filename or '').suffix.lower()
    if suffix not in ('.xlsx', '.xlsm'):
        raise HTTPException(400, 'xlsx 또는 xlsm 파일을 선택해 주세요.')
    contents = await file.read(30 * 1024 * 1024 + 1)
    if len(contents) > 30 * 1024 * 1024:
        raise HTTPException(400, '파일 크기는 30MB 이하여야 합니다.')
    names = {'CORE': 'CORE공정(실적)', 'TANK': 'TANK공정(실적)', '완성': '완성공정(실적)'}
    if plan_kind not in names:
        raise HTTPException(400, '지원하지 않는 공정입니다.')
    view_config = CONFIG.get('core_plan_view', {}) if plan_kind == 'CORE' else CONFIG.get('production_plan_views', {}).get(plan_kind, {})
    sheet = view_config.get('sheet_name', names[plan_kind])
    try:
        started = time.perf_counter()
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / ('plan' + suffix)
            source.write_bytes(contents)
            sheets = load_calamine_worksheets(str(source), [sheet])
            loaded = time.perf_counter()
            if sheet not in sheets:
                raise ValueError(f"'{sheet}' 시트를 찾을 수 없습니다.")
            ws = sheets[sheet]
            dates = [column for column in build_mes_date_columns(ws)
                     if normalize_kind(ws.cell(HEADER_KIND_ROW, column['col']).value) in ('계획', '실적', '미달')]
            if not any(column['kind'] == '계획' for column in dates):
                raise ValueError('계획 날짜 열을 찾지 못했습니다.')
            date_keys = [(column['date'], column['kind']) for column in dates]
            if len(date_keys) != len(set(date_keys)):
                raise ValueError('같은 날짜와 구분의 열이 중복되어 있습니다. 원본을 확인해 주세요.')
            overrides = view_config.get('part_columns', {})
            extraction_config = {**MES_SHEET_CONFIG.get(sheet, {'default_process': plan_kind}), **get_plan_extraction_config('MES', sheet), 'preserve_zero_shortages': True}
            start_override = view_config.get('core_start_col')
            extraction_config = resolve_sheet_extraction_config(sheet, extraction_config, start_override)
            frame = _extract_plan_sheet(ws, mode='mes', config=extraction_config, date_columns=dates, column_overrides=overrides, core_start_override=start_override)
            columns = resolve_part_columns(ws, overrides, extraction_config.get('core_start_col'))
            extracted = time.perf_counter()
        rows = {}
        for record in frame.to_dict('records'):
            key = int(record['원본행'])
            row = rows.setdefault(key, {'source_row': key, 'model': record['모델'], 'part': record['품번'],
                                       'core': record['CORE품번'], 'tank': record['TANK품번'], 'finish': record['완성품번'],
                                       'customer': record['고객사품번'], 'process': record['공정인쇄'], 'values': {'계획': {}, '실적': {}, '미달': {}}})
            day = record['날짜'].strftime('%Y-%m-%d')
            row['values'][record['구분']][day] = record['수량']
        result = {'sheet': sheet, 'plan_kind': plan_kind, 'dates': {kind: sorted({d['date'].strftime('%Y-%m-%d') for d in dates if d['kind'] == kind}) for kind in ('계획', '실적', '미달')},
                'rows': list(rows.values()), 'shortage_format_version': 1, 'load_seconds': round(loaded - started, 2),
                'extract_seconds': round(extracted - loaded, 2),
                'settings': {'source': CONFIG_SOURCE or '기본값 (설정 파일 없음)', 'header_date_row': HEADER_DATE_ROW,
                             'header_kind_row': HEADER_KIND_ROW, 'data_start_row': DATA_START_ROW,
                             'columns': {key: get_column_letter(columns[key]) if columns.get(key) else None for key in ('core_part_col', 'tank_part_col', 'finish_part_col')},
                             'overrides': list(overrides) or (['core_part_col', 'tank_part_col', 'finish_part_col'] if extraction_config.get('core_start_col') is not None else [])}}
        if save:
            version_id = actuals.save_plan(file.filename, actuals.digest(contents), result)
            result['version'] = {'id': version_id, 'filename': Path(file.filename).name}
        return result
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    except Exception as exc:
        raise HTTPException(400, f'{plan_kind} 계획을 읽지 못했습니다. 파일과 시트 형식을 확인해 주세요.') from exc


@app.get('/api/shared-plans/{plan_id}/view')
async def shared_plan_view(plan_id: int, plan_kind: str = 'CORE'):
    with closing(actuals.connect()) as db:
        row = db.execute('SELECT views FROM shared_plan_files WHERE id=?', (plan_id,)).fetchone()
    if not row:
        raise HTTPException(404, '저장된 생산계획을 찾을 수 없습니다.')
    views = json.loads(row[0])
    if plan_kind not in views:
        raise HTTPException(404, '저장된 공정을 찾을 수 없습니다.')
    return views[plan_kind]


@app.get('/api/shared-plans/{plan_id}/shortages')
def shared_plan_shortages(plan_id: int, target_date: date, plan_kind: str = 'CORE'):
    if target_date > date.today():
        raise HTTPException(400, '어제까지의 실적을 기준으로 오늘 또는 이전 날짜만 조회할 수 있습니다.')
    with closing(actuals.connect()) as db:
        saved = db.execute('SELECT views FROM shared_plan_files WHERE id=?', (plan_id,)).fetchone()
        suffix = f' (공통계획 #{plan_id})'
        run = db.execute('SELECT id, plan_file, mes_file, base_date FROM comparison_runs WHERE substr(plan_file, -length(?)) = ? ORDER BY id DESC LIMIT 1', (suffix, suffix)).fetchone()
        items = db.execute('SELECT payload FROM comparison_items WHERE run_id=?', (run[0],)).fetchall() if run else []
    if not saved:
        raise HTTPException(404, '저장된 생산계획을 찾을 수 없습니다.')
    view = json.loads(saved[0]).get(plan_kind)
    if not view:
        raise HTTPException(404, '저장된 공정을 찾을 수 없습니다.')
    if view.get('shortage_format_version') != 1:
        raise HTTPException(400, '0인 미달 확인을 위해 생산계획 엑셀을 다시 등록해 주세요.')
    same_plan = bool(run)
    try:
        result = compare_sheet_shortages(view, target_date, [json.loads(row[0]) for row in items] if same_plan else None)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    result['mes_run'] = {'id': run[0], 'file': run[2], 'base_date': run[3]} if same_plan else None
    result['plan_kind'] = plan_kind
    return result


@app.get('/api/core-plan/latest')
def core_plan_latest(plan_kind: str = 'CORE'):
    if plan_kind not in ('CORE', 'TANK', '완성'):
        raise HTTPException(400, '지원하지 않는 공정입니다.')
    result = actuals.latest_plan(plan_kind)
    if result is None:
        raise HTTPException(404, f'저장된 {plan_kind} 계획이 없습니다.')
    return result


@app.get('/')
def index():
    return FileResponse(ROOT / 'static' / 'index.html')


class CalendarUpdate(BaseModel):
    dates: list[date] = Field(min_length=1, max_length=366)
    working: bool
    note: str = Field(default='', max_length=100)


@app.get('/api/calendar')
def calendar_list():
    with closing(connect()) as db:
        rows = db.execute('SELECT day, working, note FROM calendar ORDER BY day').fetchall()
    return [{'date': day, 'working': bool(working), 'note': note} for day, working, note in rows]


@app.put('/api/calendar')
def calendar_update(update: CalendarUpdate):
    with closing(connect()) as db, db:
        db.executemany('INSERT OR REPLACE INTO calendar(day,working,note) VALUES (?,?,?)',
                       [(d.isoformat(), int(update.working), update.note.strip()) for d in set(update.dates)])
    return {'count': len(set(update.dates))}


@app.delete('/api/calendar/{day}')
def calendar_delete(day: date):
    with closing(connect()) as db, db:
        db.execute('DELETE FROM calendar WHERE day=?', (day.isoformat(),))
    return {'ok': True}


@app.post('/api/work-orders')
async def work_orders(file: UploadFile = File(...), prefix: str = Form('FL-')):
    if Path(file.filename or '').suffix.lower() not in ('.xlsx', '.xlsm'):
        raise HTTPException(400, 'xlsx 또는 xlsm 파일을 선택해 주세요.')
    contents = await file.read(30 * 1024 * 1024 + 1)
    if len(contents) > 30 * 1024 * 1024:
        raise HTTPException(400, '파일 크기는 30MB 이하여야 합니다.')
    try:
        with closing(connect()) as db:
            overrides = read_overrides(db)
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / ('input' + Path(file.filename).suffix.lower())
            output = Path(tmp) / 'output.xlsx'
            source.write_bytes(contents)
            totals, summary = read_orders(source)
            flux = make_flux_totals(totals, overrides, prefix)
            combined = defaultdict(float, totals)
            for key, quantity in flux.items():
                if key in totals:
                    raise ValueError(f'기존 작지와 도포 작지의 품번·작업반·날짜가 중복됩니다: {key}')
                combined[key] += quantity
            write_work_order(output, combined)
            data = output.read_bytes()
        rows = [{'part': part, 'team': team, 'date': day.isoformat(), 'quantity': quantity,
                 'kind': '도포' if (part, team, day) in flux else '기존'}
                for (part, team, day), quantity in sorted(combined.items(), key=lambda item: (item[0][2], item[0][1], item[0][0]))]
        return {'matched': summary['matched_rows'], 'skipped': summary['skipped'],
                'rows': rows, 'workbook': base64.b64encode(data).decode('ascii')}
    except (ValueError, KeyError) as exc:
        raise HTTPException(400, str(exc)) from exc
    except Exception as exc:
        raise HTTPException(400, '엑셀 파일을 읽거나 변환하지 못했습니다. 파일 형식을 확인해 주세요.') from exc
