"""MES 편집 결과와 원본 기반 ERP BOM의 동시 저장 진입점."""

# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[2]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))

from pathlib import Path
import uuid

from MESBomModel import export_xlsx
from ERPPartsDb import DEFAULT_ERP_DB


def erp_output_path(mes_output):
    target = Path(mes_output).resolve()
    stem = target.stem
    stem = stem.replace('MES_BOM', 'ERP_BOM', 1) if 'MES_BOM' in stem else stem + '_ERP_BOM'
    return target.with_name(stem + '.xlsx')


MES_SHEETS = ('경로유형정보', 'BOM정보', '품목정보')


def mes_output_paths(output, sheets):
    target = Path(output).resolve()
    if set(sheets) - set(MES_SHEETS):
        raise ValueError('알 수 없는 MES 저장 항목입니다.')
    return {name: target.with_name((target.stem.replace('MES_BOM', 'MES_' + name, 1)
                                   if 'MES_BOM' in target.stem else target.stem + '_' + name) + '.xlsx')
            for name in MES_SHEETS if name in sheets}


def export_boms(project, db, mes_output, backup_db=None, include_erp=False, erp_db=DEFAULT_ERP_DB,
                mes_sheets=None):
    """ERP 사전 생성이 실패하면 MES 파일/백업도 변경하지 않는다."""
    outputs = mes_output_paths(mes_output, mes_sheets) if mes_sheets is not None else None
    if outputs == {} and not include_erp:
        raise ValueError('저장할 파일을 하나 이상 선택하세요.')
    def save_mes():
        if outputs == {}:
            return None
        return export_xlsx(project, db, next(iter(outputs.values())) if outputs else mes_output,
                           backup_db, sheet_outputs=outputs)
    if not include_erp:
        return {'mes': save_mes(), 'erp': None, 'mes_paths': outputs}
    source = Path(project.source).resolve() if project.source else None
    if source is None or not source.is_file():
        raise ValueError('ERP BOM 생성을 위한 원본 파일이 없습니다. 원본 PDM/취탈리스트를 다시 불러오세요.')
    if project.kind == 'PDM':
        from ERPComparatorPDM import run
    elif project.kind == '취탈리스트':
        from ERPComparatorChangeList import run
    else:
        raise ValueError('불러온 원본 종류(PDM/취탈리스트)를 확인할 수 없습니다. 원본을 다시 불러오세요.')
    mes_target, erp_target = Path(mes_output).resolve(), erp_output_path(mes_output)
    if source in (mes_target, erp_target, *(outputs or {}).values()):
        raise ValueError('MES/ERP 결과 파일은 원본과 다른 경로로 저장하세요.')
    erp_db_path = Path(erp_db) if erp_db else Path(DEFAULT_ERP_DB)
    use_erp_db = erp_db_path.is_file()
    temporary = erp_target.with_name('.' + erp_target.stem + '.' + uuid.uuid4().hex + '.tmp.xlsx')
    try:
        # MES에서 이동/삭제/제외한 결과가 아니라 ERP의 기존 원본 해석 규칙을 실행한다.
        details = run(source, temporary, sheet_name=project.source_sheet or None,
                      db_path=erp_db_path, skip_erp_db=not use_erp_db)
        mes_details = save_mes()
        try:
            temporary.replace(erp_target)
        except OSError as exc:
            raise RuntimeError(f'MES 저장 결과: {list(outputs.values()) if outputs else mes_target if mes_details else "선택 안 함"}\n'
                               f'ERP 최종 파일 저장 실패: {erp_target}\n'
                               'ERP 파일이 Excel에 열려 있는지 확인한 뒤 다시 저장하세요.') from exc
        return {'mes': mes_details, 'mes_paths': outputs, 'erp': {'path': str(erp_target), 'rows': details[0],
                'missing_quantity': details[1], 'missing_parts': details[2],
                'sheet': details[3], 'db_used': use_erp_db}}
    finally:
        temporary.unlink(missing_ok=True)
