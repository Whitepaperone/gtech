"""Thickness checks between source side plates and MES raw materials."""

from decimal import Decimal
import json
import re


def thickness(text, leading=False):
    pattern = r'^\s*(\d+(?:\.\d+)?)\s*T\b' if leading else r'(?<![\d.])(\d+(?:\.\d+)?)\s*[Tt](?![A-Za-z])'
    values = {Decimal(m) for m in re.findall(pattern, str(text or ''))}
    if not leading:
        values.update(Decimal(m) for m in re.findall(r'(?<![A-Za-z])[Tt]\s*=?\s*(\d+(?:\.\d+)?)', str(text or '')))
    return next(iter(values)) if len(values) == 1 else None


def is_side_plate(name):
    label = str(name).upper()
    return 'SIDE' in label and 'PLATE' in label


def side_plate_warnings(project, db):
    warnings = []
    for check in project.side_plate_checks:
        core = next((n for n in project.nodes if n.part == check['core_part']), None)
        if core is None:
            continue
        prefix = f"SIDE PLATE 두께 확인 · CORE {core.part} · {check['plate_part']}"
        expected = thickness(check['remark'])
        if expected is None:
            warnings.append(f'{prefix}: 원본 Remark의 T수를 확인하세요 ({check["remark"] or "빈칸"}).')
            continue
        if core.reuse_existing:
            codes = [r['child_code'] for r in db['bom'] if r['parent_code'] == core.part]
        else:
            codes = [n.part for n in project.children(core.id)]
        candidates = []
        for code in dict.fromkeys(codes):
            info = db['items'].get(code, {})
            node = next((n for n in project.nodes if n.part == code), None)
            name = info.get('part_name') or (node.name if node else '')
            if code.startswith(('JA', 'JC')) and (is_side_plate(name) or code in check.get('material_parts', [])):
                candidates.append(code)
        if not candidates:
            warnings.append(f'{prefix}: 원본 {expected}T / 연결된 JA·JC SIDE PLATE 원소재를 찾지 못했습니다.')
            continue
        expected_values = {thickness(c['remark']) for c in project.side_plate_checks if c['core_part'] == core.part}
        explicit = [c for c in candidates if c in check.get('material_parts', [])]
        if explicit:
            candidates = explicit
        elif len(expected_values - {None}) > 1 and len(candidates) > 1:
            warnings.append(f'{prefix}: 두께가 다른 SIDE PLATE와 원소재가 여러 개입니다. 품번별 연결을 확인하세요 (원본 {expected}T / {", ".join(candidates)}).')
            continue
        for code in candidates:
            info = db['items'].get(code, {})
            raw = json.loads(info.get('raw_json') or '{}')
            spec = info.get('specification') or next((v for k, v in raw.items() if str(k).strip() == '규격'), '')
            actual = thickness(spec, leading=True)
            legacy = thickness(spec)
            if actual is None:
                warnings.append(f'{prefix}: 원소재 {code} 규격 형식 확인 ({spec or "규격 없음"}), 원본 {expected}T'
                                + (f' / 추출 두께 {legacy}T' if legacy is not None else '')
                                + (' · 두께 불일치' if legacy is not None and legacy != expected else ''))
            elif actual != expected:
                warnings.append(f'{prefix}: 두께 불일치 · 원본 {expected}T / 원소재 {code} {actual}T (규격: {spec}).')
    return list(dict.fromkeys(warnings))
