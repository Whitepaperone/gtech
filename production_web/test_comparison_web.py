import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from fastapi.testclient import TestClient
import actuals
import app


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
        self.assertEqual(self.client.put(f"/api/comparisons/items/{item['id']}", json={'status':'보류','note':'확인'}).status_code, 200)
        self.assertEqual(self.client.get('/api/comparisons/latest').json()['items'][0]['status'], '보류')
        self.assertEqual(self.client.put(f"/api/comparisons/items/{item['id']}", json={'status':'잘못됨'}).status_code, 400)

    def test_plan_versions_are_separated_by_process(self):
        for kind in ('CORE', 'TANK', '완성'):
            actuals.save_plan('plan.xlsx', 'hash', {'sheet':kind,'plan_kind':kind,'rows':[{'core':'C'}]})
        self.assertEqual(actuals.latest_plan('CORE')['sheet'], 'CORE')
        self.assertEqual(actuals.latest_plan('TANK')['sheet'], 'TANK')
        self.assertEqual(actuals.latest_plan('완성')['sheet'], '완성')

if __name__ == '__main__':
    unittest.main()
