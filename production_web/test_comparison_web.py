import tempfile
import io
import json
from contextlib import closing
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from fastapi.testclient import TestClient
import actuals
import app
from openpyxl import load_workbook
from openpyxl import Workbook
from plan.ExtractPlan import map_workcenter_and_team
from plan import ExtractPlan
from plan.ShortageCalculation import calculate_sheet_shortages


class ComparisonWebTests(unittest.TestCase):
    def test_shortages_use_first_day_baseline_and_exclude_target_day(self):
        view = {'dates': {'미달':['2026-12-01','2026-12-03'], '계획':['2026-12-01','2026-12-02','2026-12-03'], '실적':['2026-12-01','2026-12-02','2026-12-03']}, 'rows': [
            {'source_row':35,'part':'C1','core':'C1','tank':'T1','finish':'F1','values':{'미달':{'2026-12-01':2,'2026-12-03':4},'계획':{'2026-12-01':3,'2026-12-02':1,'2026-12-03':100},'실적':{'2026-12-01':1,'2026-12-02':1}}},
            {'source_row':36,'part':'C1','core':'C1','tank':'T2','finish':'F2','values':{'미달':{'2026-12-01':0},'계획':{'2026-12-01':2},'실적':{'2026-12-01':1}}},
            {'source_row':37,'part':'C2','values':{'미달':{},'계획':{},'실적':{}}},
        ]}
        result = calculate_sheet_shortages(view, '2026-12-03')
        self.assertEqual(result['rows'][0]['estimated'], 4)
        self.assertEqual(result['rows'][0]['difference'], 0)
        self.assertEqual(result['rows'][1]['estimated'], 1)
        self.assertIsNone(result['rows'][2]['estimated'])
        result = app.compare_sheet_shortages(view, '2026-12-03', [{'품번':'C1','날짜':'2026-12-01','작업지시수량':4}, {'품번':'C1','날짜':'2026-12-02','작업지시수량':1}])
        self.assertEqual(result['rows'][0]['mes_differences'], [{'date':'2026-12-01','plan':5.0,'order':4.0}])
        self.assertEqual(result['rows'][1]['mes_differences'], result['rows'][0]['mes_differences'])
        view['dates']['실적'].remove('2026-12-02')
        result = calculate_sheet_shortages(view, '2026-12-03')
        self.assertEqual(result['missing_dates'], ['2026-12-02'])
        self.assertIsNone(result['rows'][0]['estimated'])

    def test_core_start_column_and_zero_shortage_are_extracted(self):
        ws = Workbook().active
        ws.title = 'CORE공정(실적)'
        ws.cell(ExtractPlan.HEADER_DATE_ROW, 2, '모델')
        ws.cell(ExtractPlan.HEADER_DATE_ROW, 7, pd.Timestamp('2026-12-01').to_pydatetime())
        ws.cell(ExtractPlan.HEADER_KIND_ROW, 7, '미달')
        row = ExtractPlan.DATA_START_ROW
        for col, value in [(2,'MODEL'),(4,'C1'),(5,'T1'),(6,'F1'),(7,0)]:
            ws.cell(row, col, value)
        result = ExtractPlan._extract_plan_sheet(ws, mode='mes', config={'default_process':'CORE','core_start_col':'D','preserve_zero_shortages':True}, date_columns=[{'col':7,'date':pd.Timestamp('2026-12-01'),'kind':'미달'}])
        self.assertEqual(result[['CORE품번','TANK품번','완성품번','수량']].iloc[0].tolist(), ['C1','T1','F1',0])

    def test_common_core_column_and_legacy_precedence(self):
        with patch.dict(ExtractPlan.PLAN_SHEET_CONFIG, {'sheet': {'core_start_col':'D'}}, clear=True):
            self.assertEqual(ExtractPlan.resolve_sheet_extraction_config('sheet', {'core_start_col':'B'})['core_start_col'], 'D')
            self.assertEqual(ExtractPlan.resolve_sheet_extraction_config('sheet', {'core_start_col':'B'}, 'E')['core_start_col'], 'E')
            self.assertEqual(ExtractPlan.resolve_sheet_extraction_config('legacy', {'core_start_col':'B'})['core_start_col'], 'B')

    def test_standalone_work_order_extraction_uses_common_core_start(self):
        ws = Workbook().active
        ws.title = 'CORE공정(실적)'
        ws.cell(ExtractPlan.HEADER_DATE_ROW, 2, '모델')
        ws.cell(ExtractPlan.HEADER_DATE_ROW, 7, pd.Timestamp('2026-12-01').to_pydatetime())
        ws.cell(ExtractPlan.HEADER_KIND_ROW, 7, '계획')
        for col, value in [(2,'MODEL'),(4,'C1'),(5,'T1'),(6,'F1'),(7,3)]:
            ws.cell(ExtractPlan.DATA_START_ROW, col, value)
        with patch.dict(ExtractPlan.PLAN_SHEET_CONFIG, {ws.title:{'core_start_col':'D'}}, clear=True), patch.dict(ExtractPlan.MES_SHEET_CONFIG, {ws.title:{'default_process':'CORE'}}, clear=True), patch.object(ExtractPlan, 'load_calamine_worksheets', return_value={ws.title:ws}):
            result = ExtractPlan.extract_work_order_file('unused.xlsx')
        self.assertEqual(result[['CORE품번','TANK품번','완성품번','수량']].iloc[0].tolist(), ['C1','T1','F1',3])

    def test_shortage_endpoint_uses_only_comparisons_for_selected_plan(self):
        view = {'shortage_format_version':1, 'dates':{'미달':['2026-01-01'],'계획':['2026-01-01'],'실적':['2026-01-01']},'rows':[{'source_row':35,'part':'C1','core':'C1','finish':'F1','values':{'미달':{'2026-01-01':2},'계획':{'2026-01-01':3},'실적':{'2026-01-01':1}}}]}
        with closing(actuals.connect()) as db, db:
            plan_id = db.execute('INSERT INTO shared_plan_files(filename,file_hash,views,normalized) VALUES (?,?,?,?)', ('plan.xlsx','hash',json.dumps({'CORE':view}), '[]')).lastrowid
            run_id = db.execute('INSERT INTO comparison_runs(plan_file,mes_file,base_date) VALUES (?,?,?)', (f'plan.xlsx (공통계획 #{plan_id})','mes.xlsx','2026-01-02')).lastrowid
            db.execute('INSERT INTO comparison_items(run_id,payload) VALUES (?,?)', (run_id,json.dumps({'품번':'C1','날짜':'2026-01-01','작업지시수량':2})))
            db.execute('INSERT INTO comparison_runs(plan_file,mes_file,base_date) VALUES (?,?,?)', ('other.xlsx (공통계획 #999)','other.xlsx','2026-01-02'))
        response = self.client.get(f'/api/shared-plans/{plan_id}/shortages', params={'target_date':'2026-01-02','plan_kind':'CORE'})
        self.assertEqual(response.status_code, 200, response.text)
        result = response.json()
        self.assertEqual(result['mes_run']['id'], run_id)
        self.assertEqual(result['rows'][0]['estimated'], 4)
        self.assertEqual(result['rows'][0]['mes_differences'][0]['order'], 2)

    def test_accessory_team_in_comparison(self):
        self.assertEqual(map_workcenter_and_team('액세사리 & HEAT SCREEN'), ('출하-액세사리','출하-액세사리'))
        plan = pd.DataFrame([{'공정':'완성','작업장명':'출하-액세사리','작업반명':'출하-액세사리','품번':'A1','날짜':'2026-11-25','구분':'계획','수량':5}])
        mes = pd.DataFrame(columns=['공정','작업장명','작업반명','품번','날짜','지시량','실적량'])
        result = app.compare_work_orders(plan,mes,today='2026-11-25').iloc[0]
        self.assertEqual(result['작업반명'],'출하-액세사리')
        self.assertEqual(result['판정'],'작업지시없음')

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.old = actuals.DB_PATH
        actuals.DB_PATH = Path(self.tmp.name) / 'test.db'
        self.client = TestClient(app.app)

    def tearDown(self):
        actuals.DB_PATH = self.old
        self.tmp.cleanup()

    def test_save_comparison_and_review(self):
        plan = pd.DataFrame([{'공정':'CORE','작업장명':'CORE조립','작업반명':'A','품번':'C1','날짜':'2026-11-25','구분':'계획','수량':5}])
        mes = pd.DataFrame(columns=['공정','작업장명','작업반명','품번','날짜','지시량','실적량'])
        with patch.object(app, 'extract_plan_all', return_value=plan), patch.object(app, 'extract_mes', return_value=mes):
            response = self.client.post('/api/comparisons', data={'base_date':'2026-11-25'}, files={'plan_file':('plan.xlsx',b'dummy'), 'mes_file':('mes.xlsx',b'dummy')})
        self.assertEqual(response.status_code, 200, response.text)
        latest = self.client.get('/api/comparisons/latest').json()
        item = latest['items'][0]
        self.assertEqual(item['data']['판정'], '작업지시없음')
        export = self.client.post('/api/comparisons/export', json={'run_id':latest['run']['id'], 'item_ids':[item['id']]})
        self.assertEqual(export.status_code, 200, export.text)
        ws = load_workbook(io.BytesIO(export.content), data_only=True).active
        self.assertEqual([c.value for c in ws[1]][:3], ['품번','작업장','작업반명'])
        self.assertEqual([c.value for c in ws[2]], ['C1','CORE조립','A',5])
        self.assertEqual(self.client.put(f"/api/comparisons/items/{item['id']}", json={'status':'보류','note':'확인'}).status_code, 200)
        self.assertEqual(self.client.get('/api/comparisons/latest').json()['items'][0]['status'], '보류')
        self.assertEqual(self.client.put(f"/api/comparisons/items/{item['id']}", json={'status':'잘못됨'}).status_code, 400)

    def test_ambiguous_workshop_cannot_export(self):
        plan = pd.DataFrame([{'공정':'CORE','작업장명':'CORE조립','작업반명':team,'품번':'C1','날짜':'2026-11-25','구분':'계획','수량':5} for team in ('A','B')])
        mes = pd.DataFrame(columns=['공정','작업장명','작업반명','품번','날짜','지시량','실적량'])
        with patch.object(app, 'extract_plan_all', return_value=plan), patch.object(app, 'extract_mes', return_value=mes):
            response = self.client.post('/api/comparisons', data={'base_date':'2026-11-25'}, files={'plan_file':('plan.xlsx',b'dummy'), 'mes_file':('mes.xlsx',b'dummy')})
        self.assertEqual(response.status_code, 200, response.text)
        latest = self.client.get('/api/comparisons/latest').json()
        item = latest['items'][0]
        self.assertFalse(item['data']['작업장반확인'])
        self.assertEqual(self.client.post('/api/comparisons/export', json={'run_id':latest['run']['id'], 'item_ids':[item['id']]}).status_code, 400)

    def test_register_plan_and_compare_from_db(self):
        plan = pd.DataFrame([{'공정':'CORE','작업장명':'CORE조립','작업반명':'A','품번':'C1','날짜':pd.Timestamp('2026-11-25'),'구분':'계획','수량':5}])
        mes = pd.DataFrame(columns=['공정','작업장명','작업반명','품번','날짜','지시량','실적량'])
        async def fake_view(file, save, plan_kind):
            return {'sheet':plan_kind, 'plan_kind':plan_kind, 'rows':[{'part': 'C1'}]}
        with patch.object(app, 'extract_plan_all', return_value=plan), patch.object(app, 'core_plan', side_effect=fake_view):
            response = self.client.post('/api/shared-plans', files={'file':('plan.xlsx',b'dummy')})
        self.assertEqual(response.status_code, 200, response.text)
        plan_id = response.json()['id']
        self.assertEqual(self.client.get('/api/shared-plans').json()[0]['id'],plan_id)
        self.assertEqual(self.client.get(f'/api/shared-plans/{plan_id}/view?plan_kind=TANK').json()['sheet'],'TANK')
        with patch.object(app, 'extract_mes', return_value=mes), patch.object(app, 'extract_plan_all', side_effect=AssertionError('DB 계획을 다시 추출하면 안 됨')):
            result = self.client.post('/api/comparisons', data={'base_date':'2026-11-25','plan_id':str(plan_id)}, files={'mes_file':('mes.xlsx',b'dummy')})
        self.assertEqual(result.status_code, 200, result.text)
        latest = self.client.get('/api/comparisons/latest').json()
        self.assertIn(f'공통계획 #{plan_id}',latest['run']['plan_file'])
        self.assertEqual(latest['items'][0]['data']['판정'],'작업지시없음')
        with patch.object(app, 'extract_mes', return_value=mes):
            missing = self.client.post('/api/comparisons', data={'base_date':'2026-11-25','plan_id':'9999'}, files={'mes_file':('mes.xlsx',b'dummy')})
        self.assertEqual(missing.status_code,404)
        async def failed_view(file, save, plan_kind):
            if plan_kind == 'TANK':
                raise ValueError('TANK 시트 오류')
            return {'sheet':plan_kind, 'rows':[{'part':'C1'}]}
        with patch.object(app, 'extract_plan_all', return_value=plan), patch.object(app, 'core_plan', side_effect=failed_view):
            failed = self.client.post('/api/shared-plans', files={'file':('broken.xlsx',b'dummy')})
        self.assertEqual(failed.status_code,400)
        self.assertEqual([p['id'] for p in self.client.get('/api/shared-plans').json()], [plan_id])

    def test_plan_versions_are_separated_by_process(self):
        for kind in ('CORE', 'TANK', '완성'):
            actuals.save_plan('plan.xlsx', 'hash', {'sheet':kind,'plan_kind':kind,'rows':[{'core':'C'}]})
        self.assertEqual(actuals.latest_plan('CORE')['sheet'], 'CORE')
        self.assertEqual(actuals.latest_plan('TANK')['sheet'], 'TANK')
        self.assertEqual(actuals.latest_plan('완성')['sheet'], '완성')

    def test_old_orders_are_included_in_shortage_comparison(self):
        plan = pd.DataFrame([{'공정':'CORE','작업장명':'CORE조립','작업반명':'A','품번':'C1','날짜':'2026-12-02','구분':'미달','수량':5}])
        mes = pd.DataFrame([{'공정':'CORE','작업장명':'CORE조립','작업반명':'A','품번':'C1','날짜':day,'지시량':qty,'실적량':0} for day,qty in [('2026-10-31',2),('2026-11-30',5)]])
        rows = app.compare_work_orders(plan,mes,today='2026-12-02').set_index('날짜')
        self.assertEqual(rows.loc[pd.Timestamp('2026-11-30'),'판정'], '해당날짜_계획없는데작업지시있음')
        self.assertEqual(rows.loc[pd.Timestamp('2026-10-31'),'판정'], '해당날짜_계획없는데작업지시있음')
        mes.loc[1,'실적량'] = 1
        rows = app.compare_work_orders(plan,mes,today='2026-12-02').set_index('날짜')
        self.assertEqual(rows.loc[pd.Timestamp('2026-11-30'),'판정'], 'MES실적있음_수동확인')
        mes.loc[1,'실적량'] = 2
        rows = app.compare_work_orders(plan,mes,today='2026-12-02').set_index('날짜')
        self.assertEqual(rows.loc[pd.Timestamp('2026-11-30'),'판정'], '작업지시일치')
        self.assertEqual(rows.loc[pd.Timestamp('2026-10-31'),'판정'], '작업지시일치')
        # 기준일 당일의 작지는 잔량 합계에 넣지 않는다.
        mes.loc[len(mes)] = {'공정':'CORE','작업장명':'CORE조립','작업반명':'A','품번':'C1','날짜':'2026-12-02','지시량':7,'실적량':0}
        rows = app.compare_work_orders(plan,mes,today='2026-12-02').set_index('날짜')
        self.assertEqual(rows.loc[pd.Timestamp('2026-11-30'),'판정'], '작업지시일치')

    def test_comparison_saves_shortage_presence_and_mes_date_range(self):
        plan = pd.DataFrame([
            {'공정':'CORE','작업장명':'CORE','작업반명':'A','품번':'C1','날짜':'2026-12-02','구분':'미달','수량':0},
            {'공정':'CORE','작업장명':'CORE','작업반명':'A','품번':'C1','날짜':'2026-12-03','구분':'계획','수량':3},
            {'공정':'CORE','작업장명':'CORE','작업반명':'A','품번':'C2','날짜':'2026-12-03','구분':'계획','수량':1},
        ])
        mes = pd.DataFrame([{'공정':'CORE','작업장명':'CORE','작업반명':'A','품번':'C1','날짜':day,'지시량':1,'실적량':0} for day in ('2026-10-01','2026-11-30')])
        with patch.object(app, 'extract_plan_all', return_value=plan), patch.object(app, 'extract_mes', return_value=mes):
            response = self.client.post('/api/comparisons', data={'base_date':'2026-12-02'}, files={'plan_file':('plan.xlsx',b'dummy'), 'mes_file':('mes.xlsx',b'dummy')})
        self.assertEqual(response.status_code, 200, response.text)
        items = self.client.get('/api/comparisons/latest').json()['items']
        c1 = next(item['data'] for item in items if item['data']['품번'] == 'C1')
        c2 = next(item['data'] for item in items if item['data']['품번'] == 'C2')
        self.assertTrue(c1['기준일미달있음'])
        self.assertFalse(c2['기준일미달있음'])
        self.assertEqual((c1['MES파일최초일'],c1['MES파일최종일']), ('2026-10-01','2026-11-30'))

    def test_exclusions_follow_unchanged_result_and_restore(self):
        plan = pd.DataFrame([{'공정':'CORE','작업장명':'CORE조립','작업반명':'A','품번':'C1','날짜':'2026-11-25','구분':'계획','수량':5}])
        mes = pd.DataFrame(columns=['공정','작업장명','작업반명','품번','날짜','지시량','실적량'])
        def compare():
            with patch.object(app, 'extract_plan_all', return_value=plan), patch.object(app, 'extract_mes', return_value=mes):
                response = self.client.post('/api/comparisons', data={'base_date':'2026-11-25'}, files={'plan_file':('plan.xlsx',b'dummy'), 'mes_file':('mes.xlsx',b'dummy')})
            self.assertEqual(response.status_code, 200, response.text)
            return self.client.get('/api/comparisons/latest').json()
        first = compare(); item = first['items'][0]
        key = self.client.put(f"/api/comparisons/items/{item['id']}/exclude").json()['fingerprint']
        self.assertTrue(self.client.get('/api/comparisons/latest').json()['items'][0]['excluded'])
        self.assertEqual(self.client.post('/api/comparisons/export', json={'run_id':first['run']['id'],'item_ids':[item['id']]}).status_code,400)
        same = compare(); self.assertTrue(same['items'][0]['excluded'])
        self.assertEqual(same['items'][0]['fingerprint'], key)
        restored = self.client.delete(f"/api/comparisons/items/{same['items'][0]['id']}/exclusion")
        self.assertEqual(restored.status_code, 200)
        self.assertFalse(self.client.get('/api/comparisons/latest').json()['items'][0]['excluded'])
        self.client.put(f"/api/comparisons/items/{same['items'][0]['id']}/exclude")
        plan.loc[0,'수량'] = 7
        changed = compare(); self.assertFalse(changed['items'][0]['excluded'])
        self.assertEqual(len(self.client.get('/api/comparisons/exclusions').json()),1)
        self.assertEqual(self.client.delete(f'/api/comparisons/exclusions/{key}').status_code,200)
        plan.loc[0,'수량'] = 5
        self.assertFalse(compare()['items'][0]['excluded'])

if __name__ == '__main__':
    unittest.main()
