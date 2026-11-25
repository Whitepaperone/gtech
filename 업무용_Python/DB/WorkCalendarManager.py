# -*- coding: utf-8 -*-
from pathlib import Path
import sys
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "common"))
from datetime import date
import tkinter as tk
from tkinter import ttk, messagebox
from CommonUtils import select_dates
from WorkCalendar import connect


def main():
    db = connect()
    root = tk.Tk()
    root.title("근무일 달력 관리")
    root.geometry("780x530")
    day = tk.StringVar(value=date.today().isoformat())
    kind = tk.StringVar(value='휴일')
    note = tk.StringVar()
    frame = ttk.Frame(root, padding=12)
    frame.pack(fill='both', expand=True)
    ttk.Label(frame, text='\uadfc\ubb34\uc77c \ub2ec\ub825: \uc8fc\ub9d0\uc740 \uae30\ubcf8 \ud734\uc77c').pack(anchor='w')
    row = ttk.Frame(frame); row.pack(fill='x', pady=6)
    ttk.Label(row, text='날짜 (YYYY-MM-DD)').pack(side='left')
    ttk.Entry(row, textvariable=day, width=12).pack(side='left', padx=4)
    ttk.Combobox(row, textvariable=kind, values=('휴일', '근무일'), state='readonly', width=8).pack(side='left', padx=4)
    ttk.Entry(row, textvariable=note, width=20).pack(side='left', padx=4)
    def choose_days():
        chosen = select_dates(root, initial_date=day.get())
        if chosen is None:
            return
        db.executemany('INSERT OR REPLACE INTO calendar(day, working, note) VALUES (?, ?, ?)',
                       [(d.isoformat(), int(kind.get() == '근무일'), note.get().strip()) for d in chosen])
        db.commit()
        refresh()
    ttk.Button(row, text='여러 날짜 등록', command=choose_days).pack(side='left', padx=4)
    tree = ttk.Treeview(frame, columns=('day','kind','note'), show='headings', height=12)
    for col, title in [('day','날짜'),('kind','구분'),('note','메모')]:
        tree.heading(col, text=title)
    tree.pack(fill='both', expand=True, pady=6)
    def refresh():
        tree.delete(*tree.get_children())
        for d, working, memo in db.execute('SELECT day, working, note FROM calendar ORDER BY day'):
            tree.insert('', 'end', iid=d, values=(d, '근무일' if working else '휴일', memo))
    def save_day():
        try:
            d = date.fromisoformat(day.get().strip()).isoformat()
            db.execute('INSERT OR REPLACE INTO calendar(day, working, note) VALUES (?, ?, ?)', (d, int(kind.get() == '근무일'), note.get().strip()))
            db.commit(); refresh()
        except ValueError:
            messagebox.showerror('날짜 오류', '날짜를 YYYY-MM-DD 형식으로 입력하세요.')
    def delete_day():
        for selected in tree.selection():
            db.execute('DELETE FROM calendar WHERE day=?', (selected,))
        db.commit(); refresh()
    ttk.Button(row, text='등록/수정', command=save_day).pack(side='left', padx=4)
    ttk.Button(frame, text='선택한 예외 삭제', command=delete_day).pack(anchor='w')
    def close():
        db.close()
        root.destroy()
    root.protocol('WM_DELETE_WINDOW', close)
    refresh()
    root.mainloop()

if __name__ == '__main__':
    main()
