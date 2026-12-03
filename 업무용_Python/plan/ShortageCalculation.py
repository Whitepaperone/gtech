"""생산계획 행의 시작 미달을 계산하는 공통 로직. 저장이나 MES 수정은 하지 않는다."""
from datetime import date, timedelta


def calculate_sheet_shortages(view, target_date):
    target = date.fromisoformat(str(target_date))
    start = target.replace(day=1)
    days = [(start + timedelta(days=i)).isoformat() for i in range((target - start).days)]
    headers = view.get('dates', {})
    if start.isoformat() not in headers.get('미달', []):
        raise ValueError(f'{start.isoformat()} 시작 미달 열이 없습니다.')
    missing = [day for day in days if day not in headers.get('계획', []) or day not in headers.get('실적', [])]
    results = []
    for row in view.get('rows', []):
        values = row.get('values', {})
        shortages = values.get('미달', {})
        baseline = shortages.get(start.isoformat())
        planned = sum(float(values.get('계획', {}).get(day, 0)) for day in days)
        actual = sum(float(values.get('실적', {}).get(day, 0)) for day in days)
        estimated = None if baseline is None or missing else float(baseline) + planned - actual
        current = shortages.get(target.isoformat())
        results.append({
            'source_row': row.get('source_row'), 'part': row.get('part', ''),
            'core': row.get('core', ''), 'tank': row.get('tank', ''),
            'finish': row.get('finish', ''), 'process': row.get('process', ''),
            'baseline': baseline, 'planned': planned, 'actual': actual,
            'estimated': estimated, 'sheet_shortage': current,
            'difference': None if estimated is None or current is None else estimated - float(current),
        })
    return {'start_date': start.isoformat(), 'target_date': target.isoformat(),
            'days': days, 'missing_dates': missing, 'rows': results}
