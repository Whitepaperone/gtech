"""근태 파일 선택 → 기간 확인 → 직원 확인용 엑셀 저장."""
import queue
import re
import tempfile
import threading
import tkinter as tk
import zipfile
from datetime import date
from pathlib import Path
from tkinter import messagebox, ttk, filedialog
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from common.CommonUtils import create_progress_window, select_excel_file, select_excel_save_file
from AttendanceExtract import read_rows
from AttendanceReview import prepare
from AttendanceWorkbook import write_workbook
from AttendanceTeams import load_teams, group_teams


def suggested_period(path):
    days = [date.fromisoformat(r['근무일자'][:10]) for _, _, r in read_rows(path)]
    if not days:
        raise ValueError('근태 데이터가 없습니다.')
    first, last = min(days), max(days)
    match = re.search(r'(\d{1,2})월\s*(\d{1,2})일\s*[~～-]\s*(\d{1,2})월\s*(\d{1,2})일', Path(path).stem)
    if match:
        sm, sd, em, ed = map(int, match.groups())
        start = date(first.year, sm, sd)
        end = date(first.year + ((em, ed) < (sm, sd)), em, ed)
        if start <= first <= last <= end:
            return start, end
    return first, last


def save_review(source, start, end, destination, progress=lambda *_: None, teams_path=None):
    source, destination = Path(source).resolve(), Path(destination).resolve()
    if source == destination:
        raise ValueError('원본과 다른 저장 파일을 선택해주세요.')
    progress(15, '근태 데이터를 읽고 계산하고 있습니다.')
    data = prepare(source, start, end)
    employee_count = len(data['sheets'])
    if teams_path:
        data = group_teams(data, load_teams(teams_path))
    warnings = sum('확인 필요' in row[5] or '원본 데이터 없음' in row[5]
                   for employee in data['sheets'] for row in employee['rows'])
    progress(50, '직원 확인용 엑셀을 만들고 있습니다.')
    destination.parent.mkdir(parents=True, exist_ok=True)
    # 임시 파일이 완성되고 검증된 뒤에만 사용자가 고른 파일을 교체합니다.
    with tempfile.TemporaryDirectory(prefix='attendance_'):
        with tempfile.NamedTemporaryFile(suffix='.xlsx', dir=destination.parent, delete=False) as f:
            staging = Path(f.name)
        try:
            write_workbook(data, staging)
            with zipfile.ZipFile(staging) as workbook:
                if workbook.testzip() is not None or 'xl/workbook.xml' not in workbook.namelist():
                    raise ValueError('저장된 엑셀 파일 검증에 실패했습니다.')
            progress(90, '저장 파일을 확인하고 있습니다.')
            staging.replace(destination)
        finally:
            staging.unlink(missing_ok=True)
    progress(100, '저장 완료')
    return employee_count, warnings


class AttendanceApp:
    def __init__(self, root):
        self.root = root
        root.title('직원 근태 확인표 만들기')
        root.geometry('740x340')
        root.resizable(False, False)
        self.source = tk.StringVar()
        import sys
        default_teams = (Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).parent) / '작업반설정.txt'
        self.teams = tk.StringVar(value=str(default_teams) if default_teams.is_file() else '')
        if default_teams.is_file():
            try:
                load_teams(default_teams)
            except ValueError:
                self.teams.set('')
        self.start, self.end = tk.StringVar(), tk.StringVar()
        frame = ttk.Frame(root, padding=20)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, text='근태 원본 파일').grid(row=0, column=0, sticky='w')
        ttk.Entry(frame, textvariable=self.source, width=65, state='readonly').grid(row=1, column=0, columnspan=3, pady=8)
        self.open_button = ttk.Button(frame, text='파일 열기', command=self.choose)
        self.open_button.grid(row=1, column=3, padx=8)
        ttk.Label(frame, text='시작일 (YYYY-MM-DD)').grid(row=2, column=0, sticky='w', pady=(12,4))
        ttk.Label(frame, text='종료일 (YYYY-MM-DD)').grid(row=2, column=2, sticky='w', pady=(12,4))
        ttk.Entry(frame, textvariable=self.start, width=20).grid(row=3, column=0, sticky='w')
        ttk.Entry(frame, textvariable=self.end, width=20).grid(row=3, column=2, sticky='w')
        self.save_button = ttk.Button(frame, text='엑셀로 저장', command=self.save)
        ttk.Label(frame, text='작업반 설정 (선택하지 않으면 직원별 시트)').grid(row=4,column=0,columnspan=3,sticky='w',pady=(15,0))
        ttk.Entry(frame, textvariable=self.teams, width=65, state='readonly').grid(row=5,column=0,columnspan=3,pady=8)
        self.team_button = ttk.Button(frame,text='설정 파일 선택',command=self.choose_teams)
        self.team_button.grid(row=5,column=3,padx=8)
        self.clear_button = ttk.Button(frame,text='직원별로 출력',command=lambda:self.teams.set(''))
        self.clear_button.grid(row=6,column=2)
        self.save_button.grid(row=6, column=0, columnspan=2, pady=15)
        self.events = queue.Queue()
        self.busy = False
        root.protocol('WM_DELETE_WINDOW', self.close)

    def close(self):
        if not self.busy:
            self.root.destroy()

    def choose_teams(self):
        selected = filedialog.askopenfilename(parent=self.root,title='작업반 설정 선택',filetypes=[('작업반 설정','*.txt')])
        if selected:
            try:
                load_teams(selected)
            except Exception as exc:
                messagebox.showerror('작업반 설정 오류',str(exc),parent=self.root)
                return
            self.teams.set(selected)

    def choose(self):
        selected = select_excel_file('근태 원본 엑셀 선택', parent=self.root,
                                     initial_path=self.source.get() or None,
                                     filetypes=[('Excel 통합 문서', '*.xlsx *.xlsm')])
        if not selected:
            return
        try:
            start, end = suggested_period(selected)
        except Exception as exc:
            messagebox.showerror('파일 확인', str(exc), parent=self.root)
            return
        self.source.set(selected)
        self.start.set(start.isoformat())
        self.end.set(end.isoformat())

    def save(self):
        if self.busy:
            return
        try:
            if not self.source.get():
                raise ValueError('근태 원본 파일을 먼저 선택해주세요.')
            start, end = date.fromisoformat(self.start.get()), date.fromisoformat(self.end.get())
            if end < start:
                raise ValueError('종료일은 시작일 이후여야 합니다.')
        except ValueError as exc:
            messagebox.showerror('입력 확인', str(exc), parent=self.root)
            return
        destination = select_excel_save_file('직원 근태 확인표 저장', self.source.get(), '직원근태확인표', parent=self.root)
        if not destination:
            return
        self.busy = True
        for button in (self.open_button, self.save_button, self.team_button, self.clear_button):
            button.config(state='disabled')
        self.progress_window, self.update_progress = create_progress_window(self.root, '근태 확인표 생성 중')
        self.progress_window.protocol('WM_DELETE_WINDOW', lambda: None)
        self.progress_window.grab_set()
        source = self.source.get()
        teams_path = self.teams.get() or None
        def worker():
            try:
                result = save_review(source, start, end, destination,
                                     lambda percent, text: self.events.put(('progress', (percent, text))), teams_path=teams_path)
                self.events.put(('done', (destination, result)))
            except Exception as exc:
                self.events.put(('error', str(exc)))
        threading.Thread(target=worker, daemon=True).start()
        self.root.after(100, self.poll)

    def poll(self):
        try:
            while True:
                kind, value = self.events.get_nowait()
                if kind == 'progress':
                    self.update_progress(*value)
                else:
                    self.progress_window.destroy()
                    self.busy = False
                    for button in (self.open_button, self.save_button, self.team_button, self.clear_button):
                        button.config(state='normal')
                    if kind == 'error':
                        messagebox.showerror('저장 실패', value, parent=self.root)
                    else:
                        path, (employees, warnings) = value
                        text = f'{employees}명 근태 확인표 저장 완료\n{path}'
                        if warnings:
                            messagebox.showwarning('확인할 근태 기록', text + f'\n\n비고 확인 필요: {warnings}건\n직원별 비고를 확인해주세요.', parent=self.root)
                        else:
                            messagebox.showinfo('저장 완료', text, parent=self.root)
                    return
        except queue.Empty:
            pass
        self.root.after(100, self.poll)


if __name__ == '__main__':
    import sys
    if len(sys.argv) == 4 and sys.argv[1] == '--self-test':
        # EXE에 포함된 Tcl 및 엑셀 저장 기능을 화면 없이 검증합니다.
        import json
        destination = Path(sys.argv[3])
        try:
            version = tk.Tcl().eval('info patchlevel')
            start, end = suggested_period(sys.argv[2])
            employees, warnings = save_review(sys.argv[2], start, end, destination)
            report = {'ok': True, 'tcl': version, 'employees': employees, 'warnings': warnings}
        except Exception as exc:
            report = {'ok': False, 'error': str(exc)}
        destination.with_suffix('.json').write_text(json.dumps(report, ensure_ascii=False), encoding='utf-8')
        sys.exit(0 if report['ok'] else 1)
    else:
        root = tk.Tk()
        AttendanceApp(root)
        root.mainloop()
