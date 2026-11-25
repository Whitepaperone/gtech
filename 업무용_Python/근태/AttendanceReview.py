"""직원 확인용 월간 자료 준비 (기간은 명시적으로 지정)."""
import argparse
import json
import re
from datetime import date, timedelta
from pathlib import Path
from AttendanceExtract import read_rows, extract, truncate_hours


def clean_note(text):
    excluded = {'평일', '정상출근', '정상퇴근', '휴일', '휴일출근', '휴일퇴근',
                '휴일근무', '연장근무', '연장퇴근', '연장', '조퇴'}
    return ' / '.join(part.strip() for part in re.split(r'[/,;·]', text)
                      if part.strip() and re.sub(r'\s+', '', part) not in excluded)


def prepare(path, start, end):
    employees = {}
    for sheet, row, record in read_rows(path):
        key = (record.get('사원번호', ''), record.get('이름', ''))
        day = date.fromisoformat(record['근무일자'][:10])
        if not start <= day <= end:
            continue
        records = employees.setdefault(key, {})
        if day in records:
            raise ValueError(f'중복 근태: {key} {day}')
        records[day] = record
    if not employees:
        raise ValueError('기간 내 직원 데이터 없음')
    sheets = []
    for (employee_id, name), records in employees.items():
        rows = []
        holidays = []
        day = start
        while day <= end:
            record = records.get(day)
            values = [day.isoformat(), name, None, None, None, '원본 데이터 없음']
            if record:
                result = extract(record, round_hours=False)
                schedule = record.get('근무스케줄', '').strip()
                if schedule and schedule != '평일' and not any(t in schedule for t in ('연차', '휴가', '반차', '병가')):
                    holidays.append(day.isoformat())
                notes = []
                for field in ('출근판정', '퇴근판정', '수정 사유', '사용자정의 1'):
                    text = clean_note(record.get(field, '').strip())
                    if text and text not in notes:
                        notes.append(text)
                if any(t in schedule for t in ('연차', '휴가', '반차', '병가')) and schedule not in notes:
                    notes.append(schedule)
                if result['경고']:
                    notes.insert(0, '확인 필요: ' + result['경고'])
                def number(field):
                    return truncate_hours(result[field]) if result[field] != '' else None
                values = [day.isoformat(), name, number('연장근무시간'), number('22시이후근무시간'),
                          number('지각외출조퇴시간'), ' / '.join(notes)]
            rows.append(values)
            day += timedelta(days=1)
        sheets.append({'name': name, 'employeeId': employee_id, 'rows': rows, 'holidays': holidays})
    return {'start': start.isoformat(), 'end': end.isoformat(), 'sheets': sheets}


if __name__ == '__main__':
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('input', type=Path)
    p.add_argument('--start', type=date.fromisoformat, required=True)
    p.add_argument('--end', type=date.fromisoformat, required=True)
    p.add_argument('--output', type=Path, default=Path('outputs/attendance_review/review.json'))
    args = p.parse_args()
    if args.end < args.start:
        p.error('종료일은 시작일 이후여야 합니다')
    data = prepare(args.input, args.start, args.end)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(data, ensure_ascii=False), encoding='utf-8')
    print(f"직원 {len(data['sheets'])}명, 각 {(args.end-args.start).days+1}일")
