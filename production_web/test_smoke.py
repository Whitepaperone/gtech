import base64
import io
import tempfile
from datetime import date
from pathlib import Path
from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook
import app
from common.WorkCalendar import connect

with tempfile.TemporaryDirectory() as temp:
    db_path = Path(temp) / 'calendar.db'
    app.connect = lambda: connect(db_path)
    client = TestClient(app.app)
    assert client.get('/').status_code == 200
    assert client.put('/api/calendar', json={'dates': ['2026-11-30', '2026-12-01'], 'working': False, 'note': 'holiday'}).json()['count'] == 2
    assert len(client.get('/api/calendar').json()) == 2
    assert client.delete('/api/calendar/2026-12-01').status_code == 200
    wb = Workbook()
    ws = wb.active
    ws.append(['품번', '거래처명', '잔량', '납품요청일'])
    ws.append(['123', '지텍_Tube Plate', 5, date(2026, 11, 27)])
    ws.append(['456', '지텍_Inner Fin', 2, date(2026, 11, 27)])
    stream = io.BytesIO()
    wb.save(stream)
    result = client.post('/api/work-orders', data={'prefix':'FL-'}, files={'file': ('orders.xlsx', stream.getvalue(), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')})
    assert result.status_code == 200, result.text
    data = result.json()
    assert len(data['rows']) == 3, data
    flux = [row for row in data['rows'] if row['kind'] == '도포']
    assert len(flux) == 1 and flux[0]['date'] == '2026-12-01' and flux[0]['team'] == 'TUBE PLATE FLUX'
    assert load_workbook(io.BytesIO(base64.b64decode(data['workbook']))).active.max_row == 4
    source = next(Path(__file__).resolve().parent.parent.glob('구매발주현황상세*.xlsx'), None)
    if source:
        result = client.post('/api/work-orders', data={'prefix':'FL-'}, files={'file': (source.name, source.read_bytes())})
        assert result.status_code == 200, result.text
        assert result.json()['matched'] > 0
    print('Smoke checks passed')
