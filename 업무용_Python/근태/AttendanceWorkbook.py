"""날짜는 세로, 직원별 근태는 가로로 배치한 월간 확인표."""
from collections import OrderedDict
from datetime import date, timedelta
import re
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as letter
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.page import PageMargins


def write_workbook(data, destination):
    wb = Workbook()
    wb.remove(wb.active)
    wb.calculation.fullCalcOnLoad = True
    used = set()
    start, end = date.fromisoformat(data['start']), date.fromisoformat(data['end'])
    days = [start + timedelta(days=i) for i in range((end-start).days+1)]
    for index, source in enumerate(data['sheets'], 1):
        base = re.sub(r'[\\/?*\[\]:]', '_', source['name'] if source.get('team') else f"{source['name']}_{source['employeeId'] or index}")[:31]
        name, counter = base, 1
        while name.lower() in used:
            counter += 1
            name = base[:26] + f'_{counter}'
        used.add(name.lower())
        ws = wb.create_sheet(name)
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.tabColor = '284B63'
        employees = OrderedDict()
        for row in source['rows']:
            employees.setdefault(row[1], {})[row[0]] = row
        last_col = 1 + 4 * len(employees)
        last = 7 + len(days)
        total = last + 1
        ws['A2'] = '월간 근태 확인표'
        ws['A2'].font = Font(name='맑은 고딕',size=15,bold=True)
        ws['A3'] = f"{data['start']} ~ {data['end']}   {source['name']}"
        ws['A4'] = '단위: 시간. 지각·외출·조퇴는 합산, 야간은 22시 이후. 합계는 확인된 시간만 포함합니다.'
        ws['A5'] = '각자 날짜별 시간과 월 합계를 확인한 뒤 아래 확인란에 서명해주세요.'
        ws.merge_cells('A6:A7')
        ws['A6'] = '날짜'
        ws.column_dimensions['A'].width = 12
        for offset, (employee_name, records) in enumerate(employees.items()):
            col = 2 + offset * 4
            ws.merge_cells(start_row=6,start_column=col,end_row=6,end_column=col+3)
            ws.cell(6,col,employee_name)
            for j,(title,width) in enumerate(zip(['연장','야간','지각·외출·조퇴','비고'],[7,7,12,19])):
                ws.cell(7,col+j,title)
                ws.column_dimensions[letter(col+j)].width = width
            for row_no, day in enumerate(days,8):
                record = records.get(day.isoformat())
                values = record[2:] if record else [None,None,None,'원본 데이터 없음']
                for j,value in enumerate(values):
                    cell = ws.cell(row_no,col+j,value)
                    cell.alignment = Alignment(horizontal='left' if j==3 else 'right',vertical='center',wrap_text=j==3)
                    if j < 3:
                        cell.number_format = '0.00;-0.00;;'
            for j in range(3):
                c = letter(col+j)
                ws.cell(total,col+j,f'=SUM({c}8:{c}{last})').number_format = '0.00'
            notes_col = letter(col+3)
            warning_count = sum(1 for day in days if (day.isoformat() not in records or any(t in records[day.isoformat()][5] for t in ('확인 필요', '원본 데이터 없음'))))
            ws.cell(total,col+3,warning_count)
            ws.cell(total,col+3).number_format = '"확인 필요 "0"일"'
            ws.merge_cells(start_row=total+1,start_column=col,end_row=total+1,end_column=col+3)
            ws.cell(total+1,col,'확인 서명:')
            ws.conditional_formatting.add(f'{notes_col}8:{notes_col}{last}',FormulaRule(formula=[f'OR(ISNUMBER(SEARCH("확인 필요",{notes_col}8)),ISNUMBER(SEARCH("원본 데이터 없음",{notes_col}8)))'],font=Font(color='A61B1B',bold=True)))
            if offset and offset % 3 == 0:
                ws.col_breaks.append(Break(id=col-1))
        holidays = set(source.get('holidays',[]))
        thin = Side(style='thin',color='CBD2DA')
        for row_no, day in enumerate(days,8):
            ws.cell(row_no,1,day).number_format = 'mm-dd'
            ws.row_dimensions[row_no].height = 16
            if day.weekday() >= 5 or day.isoformat() in holidays:
                for cell in ws[row_no][:last_col]:
                    cell.fill = PatternFill('solid',fgColor='EAF0F6')
        ws.cell(total,1,'월 합계')
        ws.cell(total+1,1,'직원 확인')
        for row in ws.iter_rows(min_row=6,max_row=total+1,max_col=last_col):
            for cell in row:
                cell.font = Font(name='맑은 고딕',size=9,color='253342',bold=cell.row in (6,7,total))
                if cell.row in (6,7,total,total+1) or cell.column==1:
                    cell.alignment = Alignment(horizontal='center',vertical='center',wrap_text=True)
                cell.border = Border(left=thin,right=thin,top=thin,bottom=thin)
        # 병합한 이름·날짜·서명란은 내부 구분선 없이 외곽선을 적용합니다.
        for merged in list(ws.merged_cells.ranges):
            min_col,min_row,max_col,max_row=merged.bounds
            ws.unmerge_cells(str(merged))
            ws.merge_cells(start_row=min_row,start_column=min_col,end_row=max_row,end_column=max_col)
        # 직원별 열 묶음의 양쪽 경계는 인쇄에서도 뚜렷하게 표시합니다.
        thick = Side(style='medium',color='253342')
        from copy import copy
        for offset in range(len(employees)):
            first_col = 2 + offset * 4
            end_col = first_col + 3
            for row_no in range(6,total+2):
                for col,edge in ((first_col,'left'),(end_col,'right')):
                    cell = ws.cell(row_no,col)
                    border = copy(cell.border)
                    setattr(border,edge,thick)
                    cell.border = border
            for row_no in (6,total+1):
                cell = ws.cell(row_no,first_col)
                border = copy(cell.border)
                border.left = thick
                border.right = thick
                cell.border = border
        ws.row_dimensions[6].height=23
        ws.row_dimensions[7].height=27
        ws.row_dimensions[total].height=23
        ws.row_dimensions[total+1].height=26
        ws.freeze_panes='B8'
        ws.print_area=f'A1:{letter(last_col)}{total+1}'
        ws.print_title_rows='1:7'
        ws.print_title_cols='A:A'
        ws.page_setup.orientation='landscape'
        ws.page_setup.paperSize=ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage=False
        ws.page_setup.scale=85
        ws.page_margins=PageMargins(left=.2,right=.2,top=.25,bottom=.25,header=.1,footer=.1)
    wb.save(destination)
