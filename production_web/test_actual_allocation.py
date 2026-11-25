import tempfile
import unittest
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook
from fastapi.testclient import TestClient
import actuals
import app


def workbook(day='2026-11-20', quantity=9):
    wb = Workbook()
    ws = wb.active
    ws.append(['생산일', '품번', '실적수량', '작업장명'])
    ws.append([day, 'C1', quantity, 'CORE조립'])
    stream = BytesIO()
    wb.save(stream)
    return stream.getvalue()


def plan():
    return {'sheet': 'CORE', 'rows': [
        {'source_row': 50, 'core': 'C1', 'finish': 'F1', 'values': {'계획': {'2026-11-20': 4}, '실적': {'2026-11-20': 1}, '미달': {'2026-11-19': 3}}},
        {'source_row': 51, 'core': 'C1', 'finish': 'F2', 'values': {'계획': {'2026-11-21': 4}, '실적': {}, '미달': {}}},
    ]}


class AllocationTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.old = actuals.DB_PATH
        self.old_enabled = actuals.ALLOCATION_ENABLED
        actuals.ALLOCATION_ENABLED = True
        actuals.DB_PATH = Path(self.tmp.name) / 'test.db'
        actuals.save_plan('plan.xlsx', 'hash', plan())
        self.client = TestClient(app.app)

    def tearDown(self):
        actuals.DB_PATH = self.old
        actuals.ALLOCATION_ENABLED = self.old_enabled
        self.tmp.cleanup()

    def preview(self, content):
        response = self.client.post('/api/actuals/preview', data={'scope_start': '2026-11-20', 'scope_end': '2026-11-20'}, files={'file': ('file.xlsx', content)})
        self.assertEqual(response.status_code, 200, response.text)
        return response.json()

    def test_review_save_and_date_overlap(self):
        import json
        content = workbook()
        data = self.preview(content)
        proposal = data['proposal']['allocations']
        self.assertEqual([(x['kind'], x['quantity']) for x in proposal], [('미달', 3), ('계획', 3), ('계획', 3)])
        response = self.client.post('/api/actuals', data={'file_hash': data['file_hash'], 'plan_id': 1,
            'allocations': json.dumps(proposal, ensure_ascii=False), 'selected': '[{"index":0,"quantity":2},{"index":2,"quantity":3}]', 'scope_start': data['scope_start'], 'scope_end': data['scope_end'], 'replaced': json.dumps(data['replaced'])}, files={'file': ('file.xlsx', content)})
        self.assertEqual(response.status_code, 200, response.text)
        row = self.client.get('/api/actuals').json()[0]
        self.assertEqual((row['allocated'], row['unallocated']), (5, 4))
        self.assertEqual(len(self.client.get('/api/actuals/allocations').json()), 2)
        again = self.preview(content)
        self.assertEqual(again['replaced']['rows'], 1)
        self.assertEqual(again['replaced']['allocations'], 2)
        self.assertEqual(again['changes'], [])

    def test_changed_plan_rejected(self):
        import json
        content = workbook()
        data = self.preview(content)
        actuals.save_plan('next.xlsx', 'hash2', plan())
        response = self.client.post('/api/actuals', data={'file_hash': data['file_hash'], 'plan_id': 1,
            'allocations': json.dumps(data['proposal']['allocations'], ensure_ascii=False), 'selected': '[{"index":0,"quantity":3}]', 'scope_start': data['scope_start'], 'scope_end': data['scope_end'], 'replaced': json.dumps(data['replaced'])}, files={'file': ('file.xlsx', content)})
        self.assertEqual(response.status_code, 400)
        self.assertEqual(self.client.get('/api/actuals').json(), [])

    def test_overlapping_reupload_replaces_current_preserves_history(self):
        import json
        def commit(content):
            data = self.preview(content)
            response = self.client.post('/api/actuals', data={'file_hash': data['file_hash'], 'plan_id': 1,
                'allocations': json.dumps(data['proposal']['allocations'], ensure_ascii=False), 'selected': '[]',
                'scope_start': data['scope_start'], 'scope_end': data['scope_end'], 'replaced': json.dumps(data['replaced'])}, files={'file': ('file.xlsx', content)})
            self.assertEqual(response.status_code, 200, response.text)
            return data
        commit(workbook(quantity=9))
        second = commit(workbook(quantity=5))
        self.assertEqual(second['changes'][0]['difference'], -4)
        self.assertEqual(self.client.get('/api/actuals/summary').json()[0]['quantity'], 5)
        db = actuals.connect()
        try:
            self.assertEqual(db.execute('SELECT COUNT(*) FROM actuals').fetchone()[0], 2)
            self.assertEqual(db.execute('SELECT COUNT(*) FROM actuals WHERE active=1').fetchone()[0], 1)
        finally:
            db.close()

    def test_reupload_excludes_old_allocations_from_recommendation(self):
        import json
        def commit(content, choices):
            preview = self.preview(content)
            response = self.client.post('/api/actuals', data={'file_hash': preview['file_hash'], 'plan_id': 1,
                'allocations': json.dumps(preview['proposal']['allocations'], ensure_ascii=False),
                'selected': json.dumps(choices), 'scope_start': preview['scope_start'], 'scope_end': preview['scope_end'],
                'replaced': json.dumps(preview['replaced'])}, files={'file': ('file.xlsx', content)})
            self.assertEqual(response.status_code, 200, response.text)
        content = workbook(quantity=9)
        commit(content, [{'index': 0, 'quantity': 3}])
        new = self.preview(workbook(quantity=5))
        self.assertEqual(new['replaced']['allocations'], 1)
        self.assertEqual(new['proposal']['allocations'][0]['quantity'], 3)
        commit(workbook(quantity=5), [{'index': 0, 'quantity': 2}])
        self.assertEqual(len(self.client.get('/api/actuals/allocations').json()), 1)
        self.assertEqual(self.client.get('/api/actuals').json()[0]['allocated'], 2)

    def test_disabled_allows_import_without_allocation(self):
        import json
        actuals.ALLOCATION_ENABLED = False
        content = workbook()
        preview = self.preview(content)
        self.assertEqual(preview['proposal']['allocations'], [])
        response = self.client.post('/api/actuals', data={'file_hash': preview['file_hash'], 'plan_id': 0,
            'allocations': '[]', 'selected': '[]', 'scope_start': preview['scope_start'], 'scope_end': preview['scope_end'],
            'replaced': json.dumps(preview['replaced'])}, files={'file': ('file.xlsx', content)})
        self.assertEqual(response.status_code, 200, response.text)
        self.assertEqual(self.client.get('/api/actuals/allocations').json(), [])

    def test_disabled_preserves_existing_allocation_during_replacement(self):
        import json
        content = workbook()
        preview = self.preview(content)
        response = self.client.post('/api/actuals', data={'file_hash': preview['file_hash'], 'plan_id': 1,
            'allocations': json.dumps(preview['proposal']['allocations'], ensure_ascii=False),
            'selected': '[{"index":0,"quantity":2}]', 'scope_start': preview['scope_start'],
            'scope_end': preview['scope_end'], 'replaced': json.dumps(preview['replaced'])}, files={'file': ('file.xlsx', content)})
        self.assertEqual(response.status_code, 200, response.text)
        actuals.ALLOCATION_ENABLED = False
        blocked = self.client.post('/api/actuals/preview', data={'scope_start':'2026-11-20','scope_end':'2026-11-20'}, files={'file':('new.xlsx',workbook(quantity=5))})
        self.assertEqual(blocked.status_code, 400)
        self.assertEqual(len(self.client.get('/api/actuals/allocations').json()), 1)

    def test_summary_groups_dates_and_flags_excluded_without_losing_rows(self):
        rows = [
            {'row': 3, 'date': '2026-11-20', 'part': 'C1', 'process': 'CORE조립', 'workcenter': 'CORE조립', 'quantity': 2},
            {'row': 4, 'date': '2026-11-20', 'part': 'C1', 'process': 'CORE조립', 'workcenter': 'CORE조립', 'quantity': 3},
            {'row': 5, 'date': '2026-11-21', 'part': 'C1', 'process': 'Leak Test', 'workcenter': 'LEAK TEST', 'quantity': 7},
        ]
        summary = actuals.summarize_actuals(rows)
        self.assertEqual(len(summary), 2)
        self.assertEqual((summary[0]['quantity'], summary[0]['source_rows']), (5, [3, 4]))
        self.assertTrue(summary[1]['excluded'])

if __name__ == '__main__':
    unittest.main()
