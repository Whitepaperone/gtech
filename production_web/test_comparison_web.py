import tempfile
import io
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from fastapi.testclient import TestClient
import actuals
import app
from openpyxl import load_workbook


class ComparisonWebTests(unittest.TestCase):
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

    def test_plan_versions_are_separated_by_process(self):
        for kind in ('CORE', 'TANK', '완성'):
            actuals.save_plan('plan.xlsx', 'hash', {'sheet':kind,'plan_kind':kind,'rows':[{'core':'C'}]})
        self.assertEqual(actuals.latest_plan('CORE')['sheet'], 'CORE')
        self.assertEqual(actuals.latest_plan('TANK')['sheet'], 'TANK')
        self.assertEqual(actuals.latest_plan('완성')['sheet'], '완성')

    def test_prior_month_orders_match_only_within_shortage_window(self):
        plan = pd.DataFrame([{'공정':'CORE','작업장명':'CORE조립','작업반명':'A','품번':'C1','날짜':'2026-12-02','구분':'미달','수량':5}])
        mes = pd.DataFrame([{'공정':'CORE','작업장명':'CORE조립','작업반명':'A','품번':'C1','날짜':day,'지시량':qty,'실적량':0} for day,qty in [('2026-10-31',2),('2026-11-30',5)]])
        rows = app.compare_work_orders(plan,mes,today='2026-12-02').set_index('날짜')
        self.assertEqual(rows.loc[pd.Timestamp('2026-11-30'),'판정'], '작업지시일치')
        self.assertEqual(rows.loc[pd.Timestamp('2026-10-31'),'판정'], '해당날짜_계획없는데작업지시있음')
        mes.loc[1,'실적량'] = 1
        rows = app.compare_work_orders(plan,mes,today='2026-12-02').set_index('날짜')
        self.assertEqual(rows.loc[pd.Timestamp('2026-11-30'),'판정'], 'MES실적있음_수동확인')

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
        plan.loc[0,'수량'] = 7
        changed = compare(); self.assertFalse(changed['items'][0]['excluded'])
        self.assertEqual(len(self.client.get('/api/comparisons/exclusions').json()),1)
        self.assertEqual(self.client.delete(f'/api/comparisons/exclusions/{key}').status_code,200)
        plan.loc[0,'수량'] = 5
        self.assertFalse(compare()['items'][0]['excluded'])

if __name__ == '__main__':
    unittest.main()
