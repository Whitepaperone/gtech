"""메모장으로 관리하는 작업반:이름,이름 설정."""
from pathlib import Path
import re


def load_teams(path):
    if not path:
        return {}
    raw = Path(path).read_bytes()
    try:
        text = raw.decode('utf-8-sig')
    except UnicodeDecodeError:
        text = raw.decode('cp949')
    mapping = {}
    for line_no, line in enumerate(text.splitlines(), 1):
        line = line.strip()
        if not line or line.startswith('#'):
            continue
        if ':' not in line and '：' not in line:
            raise ValueError(f'작업반 설정 {line_no}행: 작업반명:이름 형식으로 입력해주세요.')
        team, members = re.split('[:：]', line, maxsplit=1)
        team = team.strip()
        if not team or len(team) > 31 or re.search(r'[\\/?*\[\]:]', team) or team.startswith("'") or team.endswith("'"):
            raise ValueError(f'작업반 설정 {line_no}행: 엑셀 시트명으로 사용할 수 없는 작업반명입니다.')
        names = [n.strip() for n in re.split('[,，]', members) if n.strip()]
        if not names:
            raise ValueError(f'작업반 설정 {line_no}행: 작업자 이름이 없습니다.')
        for name in names:
            if name in mapping:
                raise ValueError(f'작업반 설정 중복 이름: {name}')
            mapping[name] = team
    if not mapping:
        raise ValueError('작업반 설정에 등록된 작업자가 없습니다.')
    return mapping


def group_teams(data, mapping):
    groups = {}
    names = [s['name'] for s in data['sheets']]
    if len(set(names)) != len(names):
        raise ValueError('동명이인이 있습니다. 이름 기반 작업반 설정을 적용할 수 없습니다.')
    for employee in data['sheets']:
        team = mapping.get(employee['name'], '미지정')
        group = groups.setdefault(team, {'name': team, 'employeeId': '', 'team': True, 'members': [], 'rows': [], 'holidays': []})
        group['members'].append(employee['name'])
        group['holidays'].extend(employee.get('holidays', []))
        for original in employee['rows']:
            row = original.copy()
            group['rows'].append(row)
    return {**data, 'employeeCount': len(data['sheets']), 'sheets': list(groups.values())}
