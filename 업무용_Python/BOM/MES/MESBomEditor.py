"""실행: python MESBomEditor.py — MES 업로드 예정 BOM 편집기."""
from __future__ import annotations

# 이 프로그램과 공통 모듈의 위치를 함께 검색합니다.
import sys as _path_sys
from pathlib import Path as _Path
_base = _Path(__file__).resolve().parents[2]
for _folder in (_base, _base / 'BOM', _base / 'BOM' / 'ERP', _base / 'BOM' / 'MES', _base / 'DB', _base / '.local-python'):
    if str(_folder) not in _path_sys.path:
        _path_sys.path.append(str(_folder))


from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import uuid
from MESUserSettings import load_db_path, save_db_path

from MESBomModel import (DEFAULT_DB, FINISH, TANK, CORE, MATERIAL, ACCESSORY, ROUTES, TANK_WAREHOUSES, ISSUE_WAREHOUSES,
                         Node, Project, build_project, configure_node, export_xlsx, output_tables,
                         read_db, source_items, list_backups, load_backup, saved_exclusions, forget_exclusion,
                         item_remark, item_upload_rows, PROCESS_REMARKS, item_block_reason)


class Editor:
    def __init__(self, root):
        self.root, self.project, self.db = root, Project(), None
        self.undo_stack = []
        self.drag_id = None
        self.dirty = False
        self.db_path = tk.StringVar(value=load_db_path('MES_DB', DEFAULT_DB))
        self.kind = tk.StringVar(value='PDM')
        self.sheet = tk.StringVar()
        self.tank_warehouse = tk.StringVar(value=TANK_WAREHOUSES[0])
        self.remember_deletions = tk.BooleanVar(value=True)
        self.include_erp = tk.BooleanVar(value=True)
        self.mes_exports = {name: tk.BooleanVar(value=True) for name in ('경로유형정보', 'BOM정보', '품목정보')}
        from ERPPartsDb import DEFAULT_ERP_DB
        self.erp_db_path = tk.StringVar(value=load_db_path('ERP_DB', DEFAULT_ERP_DB))
        self.status = tk.StringVar(value='MES DB를 선택한 뒤 PDM 또는 취탈리스트를 불러오세요.')
        root.title('MES BOM 편집 — 완성조립 / TANK / CORE')
        root.geometry('1420x900')
        root.minsize(1100, 730)
        root.protocol('WM_DELETE_WINDOW', self.close)
        toolbar = ttk.Frame(root, padding=10)
        toolbar.pack(fill='x')
        ttk.Label(toolbar, text='MES DB').grid(row=0, column=0, padx=3)
        ttk.Entry(toolbar, textvariable=self.db_path, width=60).grid(row=0, column=1, columnspan=4, sticky='ew')
        ttk.Button(toolbar, text='DB 선택', command=self.choose_db).grid(row=0, column=5, padx=4)
        ttk.Combobox(toolbar, textvariable=self.kind, values=('PDM', '취탈리스트'), state='readonly', width=12).grid(row=1, column=0, pady=7)
        ttk.Label(toolbar, text='시트명 (비우면 기본)').grid(row=1, column=1)
        ttk.Entry(toolbar, textvariable=self.sheet, width=18).grid(row=1, column=2)
        ttk.Button(toolbar, text='원본 불러오기 / 자동 배치', command=self.load_source).grid(row=1, column=3, padx=5)
        ttk.Button(toolbar, text='편집본 열기', command=self.load_draft).grid(row=1, column=4, padx=3)
        ttk.Button(toolbar, text='편집본 저장', command=self.save_draft).grid(row=1, column=5, padx=3)
        ttk.Button(toolbar, text='DB 백업 열기', command=self.open_backup).grid(row=0, column=6, padx=3)
        ttk.Button(toolbar, text='제외 품번 관리', command=self.manage_exclusions).grid(row=1, column=6, padx=3)
        ttk.Checkbutton(toolbar, text='삭제 품번 기억 (엑셀 저장 시 DB 등록 / 모든 모델에 적용)',
                        variable=self.remember_deletions).grid(row=2, column=0, columnspan=7, sticky='w')
        ttk.Checkbutton(toolbar, text='ERP BOM도 생성 (불러온 원본 기준)', variable=self.include_erp).grid(row=3, column=0, columnspan=3, sticky='w')
        ttk.Label(toolbar, text='ERP DB').grid(row=3, column=3, sticky='e')
        ttk.Entry(toolbar, textvariable=self.erp_db_path, width=35).grid(row=3, column=4, columnspan=2, sticky='ew')
        ttk.Button(toolbar, text='ERP DB 선택', command=self.choose_erp_db).grid(row=3, column=6, padx=3)
        export_choices = ttk.Frame(toolbar)
        export_choices.grid(row=4, column=0, columnspan=7, sticky='w', pady=3)
        ttk.Label(export_choices, text='MES 개별 파일 저장:').pack(side='left')
        for name, variable in self.mes_exports.items():
            ttk.Checkbutton(export_choices, text=name, variable=variable).pack(side='left', padx=5)
        actions = ttk.Frame(root, padding=(10, 0, 10, 8))
        actions.pack(fill='x')
        for label, command in [('되돌리기', self.undo), ('품목 추가', self.add), ('구성 검사', self.inspect), ('선택한 엑셀 파일 저장', self.export)]:
            ttk.Button(actions, text=label, command=command).pack(side='left', padx=3)
        ttk.Label(actions, text='TANK → 완성조립 출고창고').pack(side='left', padx=(18, 4))
        ttk.Combobox(actions, textvariable=self.tank_warehouse, values=TANK_WAREHOUSES, state='readonly', width=25).pack(side='left')
        ttk.Button(actions, text='모든 TANK에 적용', command=self.apply_tank_warehouse).pack(side='left', padx=4)
        ttk.Label(root, text='드래그: 행 위쪽/아래쪽에 놓으면 앞/뒤로 정렬, 가운데는 하위로 이동   ·   우클릭: 삭제 / ASSY 생략   ·   수량 유지', padding=(12, 4)).pack(anchor='w')
        panes = ttk.Panedwindow(root, orient='horizontal')
        panes.pack(fill='both', expand=True, padx=10, pady=6)
        lookup = ttk.Frame(panes, padding=5)
        panes.add(lookup, weight=2)
        self.lookup_part = tk.StringVar()
        self.lookup_status = tk.StringVar(value='DB 원본 조회 · 편집 내용에는 반영되지 않습니다.')
        ttk.Label(lookup, text='DB BOM 조회 (완성품번 / 부분 검색)').pack(anchor='w')
        search = ttk.Frame(lookup)
        search.pack(fill='x', pady=4)
        entry = ttk.Entry(search, textvariable=self.lookup_part)
        entry.pack(side='left', fill='x', expand=True)
        entry.bind('<Return>', lambda e: self.search_database_bom())
        ttk.Button(search, text='검색', command=self.search_database_bom).pack(side='left')
        self.lookup_matches = ttk.Combobox(lookup, state='readonly')
        self.lookup_matches.pack(fill='x')
        self.lookup_matches.bind('<<ComboboxSelected>>', lambda e: self.show_database_bom())
        self.lookup_source = tk.StringVar(value='저장한 편집본 우선')
        lookup_source = ttk.Combobox(lookup, textvariable=self.lookup_source,
                                    values=('저장한 편집본 우선', 'MES 확정 DB'), state='readonly')
        lookup_source.pack(fill='x', pady=4)
        lookup_source.bind('<<ComboboxSelected>>', lambda e: self.search_database_bom())
        ttk.Button(lookup, text='취탈 참고 완성품번 조회', command=self.lookup_reference).pack(fill='x', pady=4)
        ttk.Button(lookup, text='조회한 BOM → 체크한 MES 파일 저장', command=self.export_database_bom).pack(fill='x', pady=4)
        ttk.Label(lookup, text='위 MES 체크 항목 적용 · ERP는 원본 불러오기 필요', wraplength=290).pack(anchor='w')
        lookup_body = ttk.Frame(lookup)
        lookup_body.pack(fill='both', expand=True)
        self.lookup_tree = ttk.Treeview(lookup_body, columns=('quantity', 'route', 'issue'), selectmode='browse')
        for key, title, width in [('#0', '품번', 165), ('quantity', '수량', 55),
                                  ('route', '경로코드', 150), ('issue', '출고창고', 150)]:
            self.lookup_tree.heading(key, text=title)
            self.lookup_tree.column(key, width=width, minwidth=45, stretch=False)
        lookup_y = ttk.Scrollbar(lookup_body, orient='vertical', command=self.lookup_tree.yview)
        lookup_x = ttk.Scrollbar(lookup_body, orient='horizontal', command=self.lookup_tree.xview)
        self.lookup_tree.configure(yscrollcommand=lookup_y.set, xscrollcommand=lookup_x.set)
        self.lookup_tree.grid(row=0, column=0, sticky='nsew')
        lookup_y.grid(row=0, column=1, sticky='ns')
        lookup_x.grid(row=1, column=0, sticky='ew')
        lookup_body.rowconfigure(0, weight=1)
        lookup_body.columnconfigure(0, weight=1)
        ttk.Label(lookup, textvariable=self.lookup_status, wraplength=290).pack(fill='x', pady=4)
        left, right = ttk.Frame(panes), ttk.Frame(panes, padding=10)
        panes.add(left, weight=4)
        panes.add(right, weight=2)
        columns = ('stage', 'name', 'quantity', 'unit', 'route', 'issue', 'remark')
        ttk.Style(root).configure('BOM.Treeview', rowheight=30)
        self.tree = ttk.Treeview(left, columns=columns, selectmode='browse', style='BOM.Treeview')
        self.tree.heading('#0', text='품번 / 구성')
        self.tree.column('#0', width=210, minwidth=140)
        for key, title, width in [('stage', '단계', 75), ('name', '품명', 180), ('quantity', '소진수량', 70),
                                  ('unit', '단위', 50), ('route', '경로코드', 165), ('issue', '출고창고', 160), ('remark', '품목 비고', 200)]:
            self.tree.heading(key, text=title)
            self.tree.column(key, width=width, minwidth=45)
        yscroll, xscroll = ttk.Scrollbar(left, orient='vertical', command=self.tree.yview), ttk.Scrollbar(left, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        yscroll.grid(row=0, column=1, sticky='ns')
        xscroll.grid(row=1, column=0, sticky='ew')
        left.rowconfigure(0, weight=1)
        left.columnconfigure(0, weight=1)
        order_buttons = ttk.Frame(left, padding=(0, 5))
        order_buttons.grid(row=2, column=0, sticky='ew')
        ttk.Button(order_buttons, text='▲ 위로', command=lambda: self.shift_selected(-1)).pack(side='left', padx=3)
        ttk.Button(order_buttons, text='▼ 아래로', command=lambda: self.shift_selected(1)).pack(side='left', padx=3)
        ttk.Label(order_buttons, text='같은 상위 품목 안에서 순서 변경 · Alt+↑ / Alt+↓').pack(side='left', padx=6)
        self.tree.bind('<Alt-Up>', lambda e: self.shift_selected(-1))
        self.tree.bind('<Alt-Down>', lambda e: self.shift_selected(1))
        self.tree.tag_configure(FINISH, background='#dfeaf4')
        self.tree.tag_configure(TANK, background='#e4f0e6')
        self.tree.tag_configure(CORE, background='#fff0d7')
        self.tree.tag_configure(ACCESSORY, background='#eee4fa')
        self.tree.bind('<<TreeviewSelect>>', self.select)
        self.tree.bind('<ButtonPress-1>', self.drag_start, add='+')
        self.tree.bind('<ButtonRelease-1>', self.drop, add='+')
        self.tree.bind('<B1-Motion>', self.drag_motion, add='+')
        self.tree.bind('<Button-3>', self.context)
        self.tree.bind('<Delete>', lambda e: self.delete())
        self.fields = {}
        self.reuse_flag = tk.BooleanVar(value=False)
        fields = ['part', 'name', 'stage', 'quantity', 'unit', 'route', 'receipt', 'issue', 'remark']
        labels = ['품번', '품명', '단계', '소진수량', '단위', '경로코드', '입고창고', '출고창고', '품목 비고 선택 / 직접 지정 (비우면 자동)']
        for i, (key, label) in enumerate(zip(fields, labels)):
            ttk.Label(right, text=label).grid(row=i * 2, column=0, sticky='w', pady=(4, 0))
            var = tk.StringVar()
            self.fields[key] = var
            if key == 'stage':
                widget = ttk.Combobox(right, textvariable=var, values=(FINISH, TANK, CORE, ACCESSORY, MATERIAL), state='readonly')
                widget.bind('<<ComboboxSelected>>', self.stage_changed)
            elif key == 'unit':
                widget = ttk.Combobox(right, textvariable=var, values=('EA', 'kg'), state='readonly')
            elif key == 'remark':
                widget = ttk.Combobox(right, textvariable=var, values=[''] + PROCESS_REMARKS + TANK_WAREHOUSES)
            elif key in ('route', 'receipt', 'issue'):
                widget = ttk.Combobox(right, textvariable=var)
                setattr(self, key + '_widget', widget)
            else:
                widget = ttk.Entry(right, textvariable=var)
            widget.grid(row=i * 2 + 1, column=0, sticky='ew')
        right.columnconfigure(0, weight=1)
        ttk.Checkbutton(right, text='기존 DB BOM 유지 (경로·하위 BOM 출력 제외)', variable=self.reuse_flag).grid(row=18, column=0, sticky='w', pady=5)
        ttk.Button(right, text='선택 품목에 수정 적용', command=self.apply).grid(row=19, column=0, sticky='ew', pady=8)
        ttk.Button(right, text='DB 기준 경로·창고 다시 제안', command=self.suggest).grid(row=20, column=0, sticky='ew')
        ttk.Button(right, text='액세사리 0단계로 배치', command=self.detach_accessory).grid(row=21, column=0, sticky='ew', pady=4)
        self.detail = tk.Text(right, height=6, wrap='word', state='disabled', background='#f3f5f7')
        self.detail.grid(row=22, column=0, sticky='nsew', pady=10)
        right.rowconfigure(22, weight=1)
        tabs = ttk.Notebook(root, height=155)
        tabs.pack(fill='x', padx=10)
        self.log = tk.Text(tabs, height=7, wrap='word')
        tabs.add(self.log, text='검사 / 생략 내역')
        review_panel = ttk.Frame(tabs)
        tabs.add(review_panel, text='참고·최종 차이 검토')
        self.review_tree = ttk.Treeview(review_panel, columns=('part', 'name', 'quantity', 'reason', 'decision'), show='headings', selectmode='extended', height=5)
        for key, label, width in [('part', '품번', 160), ('name', '품명', 190), ('quantity', '수량', 70), ('reason', '검토 사유', 420), ('decision', '처리', 90)]:
            self.review_tree.heading(key, text=label)
            self.review_tree.column(key, width=width)
        self.review_tree.pack(side='left', fill='both', expand=True)
        review_actions = ttk.Frame(review_panel, padding=5)
        review_actions.pack(side='right', fill='y')
        ttk.Label(review_actions, text='추가 위치는 위 트리에서 선택').pack()
        ttk.Button(review_actions, text='선택 추가 / 유지 확인', command=lambda: self.review_action(False)).pack(fill='x', pady=4)
        ttk.Button(review_actions, text='선택 제외', command=lambda: self.review_action(True)).pack(fill='x', pady=4)
        ttk.Label(root, textvariable=self.status, padding=8).pack(fill='x')
        root.bind('<Control-z>', lambda e: self.undo())

    def guard(self):
        pending = False
        if self.tree.selection():
            node = self.selected()
            pending = any(var.get().strip() != getattr(node, key) for key, var in self.fields.items()) or self.reuse_flag.get() != node.reuse_existing
        return not (self.dirty or pending) or messagebox.askyesno('편집 내용', '저장하지 않은 편집 내용이 있습니다. 계속할까요?')

    def close(self):
        if self.guard():
            save_db_path('MES_DB', self.db_path.get())
            save_db_path('ERP_DB', self.erp_db_path.get())
            self.root.destroy()

    def choose_db(self):
        path = filedialog.askopenfilename(title='MES DB 선택', filetypes=[('SQLite', '*.db')])
        if path:
            self.db_path.set(path)
            remembered = save_db_path('MES_DB', path)
            self.db = None
            self.lookup_tree.delete(*self.lookup_tree.get_children())
            self.lookup_matches.set('')
            self.lookup_matches.configure(values=())
            self.lookup_status.set('DB가 변경되었습니다. 다시 검색하세요.' if remembered else
                                   'DB가 변경되었습니다. Windows 설정 저장 권한이 없어 다음 실행에는 위치를 기억할 수 없습니다.')

    def database(self):
        # 검사/저장 시에도 최신 DB 상태를 읽는다. DB 파일에는 쓰지 않는다.
        self.db = read_db(self.db_path.get())
        return self.db

    def search_database_bom(self):
        from MESBomLookup import search_parents, read_lookup_db
        self.lookup_tree.delete(*self.lookup_tree.get_children())
        self.lookup_matches.set('')
        self.lookup_matches.configure(values=())
        query = self.lookup_part.get().strip()
        if not query:
            self.lookup_status.set('조회할 품번을 입력하세요.')
            return
        try:
            self.lookup_db = read_lookup_db(self.db_path.get(), self.lookup_source.get() == '저장한 편집본 우선')
            matches = search_parents(self.lookup_db, query)
            self.lookup_matches.configure(values=matches)
            if matches:
                self.lookup_matches.current(0)
                self.show_database_bom()
            else:
                self.lookup_status.set('일치하는 DB BOM이 없습니다. 이전 리비전이나 참고 완성품번으로 검색하세요.')
        except Exception as exc:
            self.lookup_status.set('DB 조회 실패')
            messagebox.showerror('DB BOM 조회 실패', str(exc))

    def lookup_reference(self):
        if not self.project.reference:
            self.lookup_status.set('불러온 취탈리스트의 참고 완성품번이 없습니다. 품번을 직접 입력하세요.')
            return
        self.lookup_part.set(self.project.reference)
        self.search_database_bom()

    def export_database_bom(self):
        from MESBomLookup import export_lookup
        from MESBomExport import mes_output_paths
        import re
        part = self.lookup_matches.get()
        sheets = [name for name, var in self.mes_exports.items() if var.get()]
        if not part:
            messagebox.showwarning('DB BOM 조회', '왼쪽에서 품번을 검색하고 조회 결과를 선택하세요.')
            return
        if not sheets:
            messagebox.showwarning('저장 항목 선택', '저장할 MES 항목을 하나 이상 체크하세요.')
            return
        filename = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', part).strip().rstrip('. ')
        target = filedialog.asksaveasfilename(title='조회한 DB BOM 저장 (MES 항목별 개별 파일)',
            defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')], initialfile=f'{filename}_MES_BOM_업로드.xlsx')
        if not target:
            return
        try:
            existing = [str(p) for p in mes_output_paths(target, sheets).values() if p.exists()]
            if existing and not messagebox.askyesno('파일 덮어쓰기', '\n'.join(existing) + '\n덮어쓸까요?'):
                return
            paths = export_lookup(self.lookup_db, part, target, sheets)
            item_note = '\n품목정보의 미사용 → 사용 변경 셀은 노란색으로 표시했습니다.' if '품목정보' in sheets else ''
            messagebox.showinfo('DB BOM 저장 완료', f'{self.lookup_source.get()} · {part}\n' +
                                '\n'.join(str(p) for p in paths.values()) + item_note)
        except Exception as exc:
            messagebox.showerror('DB BOM 저장 실패', str(exc))

    def show_database_bom(self):
        from MESBomLookup import bom_tree
        self.lookup_tree.delete(*self.lookup_tree.get_children())
        part = self.lookup_matches.get()
        root = self.lookup_tree.insert('', 'end', text=part, open=True)
        count = 0
        def insert(parent, rows):
            nonlocal count
            for row in rows:
                count += 1
                node = self.lookup_tree.insert(parent, 'end', text=row['part'], open=True,
                    values=(row['quantity'], row['route'], row['issue']))
                if row['note'] == '순환 참조: 조회 중단':
                    self.lookup_tree.item(node, text=row['part'] + ' (순환 참조: 조회 중단)')
                insert(node, row['children'])
        insert(root, bom_tree(self.lookup_db, part))
        self.lookup_status.set(f'{self.lookup_source.get()} · {part} · {count}행 · 하위 수량 곱셈 없음. 여러 경로는 구분 표시합니다.')

    def choose_erp_db(self):
        path = filedialog.askopenfilename(title='ERP 품목 DB 선택', filetypes=[('SQLite', '*.db')])
        if path:
            self.erp_db_path.set(path)
            if not save_db_path('ERP_DB', path):
                self.status.set('ERP DB 선택 완료. Windows 설정 저장 권한이 없어 다음 실행에는 위치를 기억할 수 없습니다.')

    def remember(self):
        self.undo_stack.append(self.project.to_json())
        self.undo_stack = self.undo_stack[-40:]
        self.dirty = True

    def undo(self):
        if self.undo_stack:
            self.project = Project.from_json(self.undo_stack.pop())
            self.dirty = True
            self.refresh()

    def load_source(self):
        if not self.guard():
            return
        path = filedialog.askopenfilename(title='취탈리스트 / PDM BOM List', filetypes=[('Excel', '*.xlsx *.xlsm *.xls')])
        if not path:
            return
        try:
            self.root.config(cursor='watch')
            self.root.update_idletasks()
            if self.kind.get() == '취탈리스트':
                from MESChangeSource import build_change_project
                project = build_change_project(path, self.database(), self.sheet.get().strip() or None)
            else:
                items, names = source_items(path, self.kind.get(), self.sheet.get().strip() or None)
                project = build_project(items, self.database(), names)
            project.source, project.kind = path, self.kind.get()
            project.source_sheet = self.sheet.get().strip()
            self.project = project
            self.undo_stack.clear()
            self.dirty = True
            self.refresh()
            self.inspect()
        except Exception as exc:
            messagebox.showerror('불러오기 실패', str(exc))
        finally:
            self.root.config(cursor='')

    def refresh(self, selected=None):
        self.tree.delete(*self.tree.get_children())
        def insert(parent):
            for n in self.project.children(parent):
                remark = item_remark(self.project, self.project.get(n.parent) if n.parent else None, n, self.db)
                self.tree.insert(parent or '', 'end', iid=n.id, text=n.part, open=True,
                                 values=(n.stage + (' (DB 유지)' if n.reuse_existing else ''), n.name, n.quantity, n.unit, n.route, n.issue, remark), tags=(n.stage,))
                insert(n.id)
        insert(None)
        self.review_tree.delete(*self.review_tree.get_children())
        for r in self.project.review:
            n = r['node']
            self.review_tree.insert('', 'end', iid=r['id'], values=(n['part'], n['name'], n['quantity'], r['reason'], r.get('decision', '미검토')))
        if selected and self.tree.exists(selected):
            self.tree.selection_set(selected)
            self.tree.see(selected)
        self.status.set(f'완성조립 / TANK / CORE / {ACCESSORY}  ·  전체 {len(self.project.nodes)}품목 / 차이 검토 {len(self.project.review)}건 / 원본 생략·제외 {len(self.project.omitted)}건')

    def selected(self):
        selection = self.tree.selection()
        if not selection:
            raise ValueError('품목을 먼저 선택하세요.')
        return self.project.get(selection[0])

    def select(self, event=None):
        if not self.tree.selection():
            return
        node = self.selected()
        for key, var in self.fields.items():
            var.set(getattr(node, key))
        self.reuse_flag.set(node.reuse_existing)
        self.stage_changed()
        self.detail.config(state='normal')
        self.detail.delete('1.0', 'end')
        self.detail.insert('end', f'원본 경로: {node.source_path}\n검토: {node.notes or "없음"}\n값을 바꾼 후 수정 적용 버튼을 누르세요.')
        self.detail.config(state='disabled')

    def stage_changed(self, event=None):
        stage = self.fields['stage'].get()
        self.route_widget['values'] = ROUTES.get(stage, [])
        if event is not None:
            if stage in ROUTES:
                self.fields['route'].set(ROUTES[stage][0])
                if stage == CORE and self.fields['part'].get().removeprefix('S-').startswith('IC'):
                    self.fields['route'].set(ROUTES[CORE][1])
            else:
                self.fields['route'].set('')
                self.fields['receipt'].set('')
            if stage == FINISH:
                self.fields['receipt'].set('출하창고')
            elif stage in (TANK, CORE, ACCESSORY):
                self.fields['receipt'].set('현장창고')
            if stage == ACCESSORY:
                self.fields['remark'].set(ACCESSORY)
            if stage == TANK:
                self.fields['issue'].set(self.tank_warehouse.get())
        db = self.db or {'items': {}}
        receipts = ['출하창고', '현장창고']
        issues = ISSUE_WAREHOUSES
        self.receipt_widget['values'] = receipts
        self.issue_widget['values'] = TANK_WAREHOUSES if stage == TANK else issues

    def apply(self):
        try:
            node = self.selected()
            previous_stage = node.stage
            if node.parent is None and self.fields['stage'].get() not in (FINISH, TANK, ACCESSORY):
                raise ValueError('0단계에는 완성조립, TANK 또는 출하-액세사리를 배치하세요.')
            if node.parent and self.fields['stage'].get() == FINISH:
                raise ValueError('완성조립은 0레벨에만 둘 수 있습니다.')
            self.remember()
            for key, var in self.fields.items():
                setattr(node, key, var.get().strip())
            if node.stage == ACCESSORY and previous_stage != ACCESSORY:
                self.project.make_accessory_root(node.id)
            node.reuse_existing = self.reuse_flag.get() and node.stage != MATERIAL
            if node.reuse_existing:
                for child in list(self.project.children(node.id)):
                    self.project.delete(child.id)
            if node.stage == MATERIAL:
                node.route = node.receipt = ''
            self.refresh(node.id)
            return True
        except Exception as exc:
            messagebox.showerror('수정 실패', str(exc))
            return False

    def commit_pending(self):
        if self.tree.selection():
            node = self.selected()
            if any(var.get().strip() != getattr(node, key) for key, var in self.fields.items()) or self.reuse_flag.get() != node.reuse_existing:
                return self.apply()
        return True

    def suggest(self):
        try:
            node = self.selected()
            self.remember()
            configure_node(node, self.database())
            if node.stage == TANK:
                node.issue = self.tank_warehouse.get()
            self.refresh(node.id)
        except Exception as exc:
            messagebox.showerror('제안 실패', str(exc))

    def apply_tank_warehouse(self):
        if self.project.nodes:
            self.remember()
            for n in self.project.nodes:
                if n.stage == TANK:
                    n.issue = self.tank_warehouse.get()
            self.refresh()

    def shift_selected(self, offset):
        if not self.tree.selection() or not self.commit_pending():
            return 'break'
        node = self.selected()
        before = self.project.to_json()
        if self.project.shift_sibling(node.id, offset):
            self.undo_stack.append(before)
            self.dirty = True
            self.refresh(node.id)
            self.tree.see(node.id)
            self.tree.focus_set()
            self.status.set(f'{node.part}: {"위로" if offset < 0 else "아래로"} 이동했습니다. · Ctrl+Z로 되돌리기')
        else:
            self.status.set('같은 상위 품목 안에서 이미 맨 위 또는 맨 아래입니다.')
        return 'break'

    def drag_start(self, event):
        self.drag_id = self.tree.identify_row(event.y)

    def drop(self, event):
        target = self.tree.identify_row(event.y)
        node_id, self.drag_id = self.drag_id, None
        if node_id and not target and self.project.get(node_id).stage == ACCESSORY:
            before = self.project.to_json()
            self.project.make_accessory_root(node_id)
            self.undo_stack.append(before)
            self.dirty = True
            self.refresh(node_id)
            return
        if node_id and target and node_id != target:
            try:
                before = self.project.to_json()
                bounds = self.tree.bbox(target)
                fraction = (event.y - bounds[1]) / bounds[3] if bounds else 0.5
                if fraction < 0.25:
                    self.project.reorder(node_id, target)
                elif fraction > 0.75:
                    self.project.reorder(node_id, target, after=True)
                else:
                    self.project.move(node_id, target)
                self.undo_stack.append(before)
                self.dirty = True
                self.refresh(node_id)
            except Exception as exc:
                messagebox.showwarning('이동 불가', str(exc))

    def drag_motion(self, event):
        target = self.tree.identify_row(event.y)
        if self.drag_id and target and target != self.drag_id:
            bounds = self.tree.bbox(target)
            if bounds:
                fraction = (event.y - bounds[1]) / bounds[3]
                action = '앞에 배치' if fraction < 0.25 else '뒤에 배치' if fraction > 0.75 else '하위로 이동'
                self.status.set(f'{self.project.get(target).part}: {action} · 놓으면 적용 / Ctrl+Z로 되돌리기')

    def context(self, event):
        node_id = self.tree.identify_row(event.y)
        if not node_id:
            return
        self.tree.selection_set(node_id)
        menu = tk.Menu(self.root, tearoff=False)
        menu.add_command(label='품목 삭제 (기억 설정 적용 / 하위 포함)', command=self.delete)
        menu.add_command(label='이번 구성에서만 삭제', command=lambda: self.delete(permanent=False))
        menu.add_command(label='이 품목만 생략 (하위 유지, 수량 그대로)', command=lambda: self.delete(True))
        menu.add_command(label='액세사리 0단계로 배치', command=self.detach_accessory)
        menu.tk_popup(event.x_root, event.y_root)

    def delete(self, promote=False, permanent=None):
        try:
            node = self.selected()
            if node.parent is None and node.stage != ACCESSORY:
                raise ValueError('완성품 루트는 삭제할 수 없습니다.')
            self.remember()
            persistent = self.remember_deletions.get() if permanent is None else permanent
            if persistent and not promote:
                self.project.exclude(node.id)
            else:
                self.project.delete(node.id, promote)
            self.refresh()
        except Exception as exc:
            messagebox.showwarning('삭제 불가', str(exc))

    def add(self):
        try:
            parent = self.selected()
            if parent.stage == MATERIAL:
                parent = self.project.get(parent.parent)
            if parent.reuse_existing:
                raise ValueError('기존 DB BOM 유지 품목입니다. 변경 대상으로 전환한 뒤 하위를 추가하세요.')
            part = simpledialog.askstring('품목 추가', '추가할 품번', parent=self.root)
            if not part or not part.strip():
                return
            db = self.database()
            info = db['items'].get(part.strip(), {})
            reason = item_block_reason(part.strip(), db, self.project.exclusions, self.project.accessory_context(parent.id))
            if reason:
                raise ValueError(reason)
            node = Node(uuid.uuid4().hex, parent.id, part.strip(), info.get('part_name', ''), MATERIAL,
                        notes='사용자 추가: 단계·수량 확인 필요')
            configure_node(node, db)
            self.remember()
            self.project.nodes.append(node)
            self.refresh(node.id)
        except Exception as exc:
            messagebox.showerror('추가 실패', str(exc))

    def inspect(self):
        try:
            if not self.commit_pending():
                return ['선택 품목 수정 적용 실패'], []
            _, _, errors, warnings = output_tables(self.project, self.database())
            self.log.delete('1.0', 'end')
            self.log.insert('end', '저장 차단 항목\n' + ('\n'.join(errors) or '없음') +
                            '\n\n검토사항\n' + ('\n'.join(warnings) or '없음') +
                            '\n\n원본 생략/제외\n' + ('\n'.join(self.project.omitted) or '없음'))
            return errors, warnings
        except Exception as exc:
            messagebox.showerror('검사 실패', str(exc))
            return [str(exc)], []

    def export(self):
        sheets = [name for name, var in self.mes_exports.items() if var.get()]
        if not sheets and not self.include_erp.get():
            messagebox.showwarning('저장 항목 선택', '저장할 파일을 하나 이상 체크하세요.')
            return
        if not sheets and not self.commit_pending():
            return
        if sheets == ['품목정보']:
            if not self.commit_pending():
                return
            try:
                _, errors = item_upload_rows(self.project, self.database())
                warnings = []
            except Exception as exc:
                messagebox.showerror('품목정보 구성 실패', str(exc))
                return
        else:
            errors, warnings = self.inspect() if sheets else ([], [])
        if errors:
            messagebox.showwarning('저장 전 수정 필요', '\n'.join(errors[:15]))
            return
        if warnings and not messagebox.askyesno('자동 분류 검토', f'검토사항 {len(warnings)}건이 있습니다. 하단 내용을 확인했고 현재 구성으로 저장할까요?'):
            return
        target = filedialog.asksaveasfilename(title='저장 폴더와 파일명 기준 선택 (정보 종류별 개별 저장)', defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')], initialfile=self.default_filename('MES_BOM_업로드.xlsx'))
        if target:
            try:
                from MESBomExport import export_boms, erp_output_path, mes_output_paths
                paths = list(mes_output_paths(target, sheets).values())
                if self.include_erp.get():
                    paths.append(erp_output_path(target))
                existing = [str(p) for p in paths if p.exists()]
                if existing and not messagebox.askyesno('파일 덮어쓰기', '\n'.join(existing) + '\n기존 파일을 덮어쓸까요?'):
                    return
                self.root.config(cursor='watch')
                self.root.update_idletasks()
                result = export_boms(self.project, self.db, target, backup_db=self.db_path.get(),
                                     include_erp=self.include_erp.get(), erp_db=self.erp_db_path.get(), mes_sheets=sheets)
                finish = self.project.primary_root()
                if finish and result['mes']:
                    self.lookup_source.set('저장한 편집본 우선')
                    self.lookup_part.set(finish.part)
                    self.search_database_bom()
                saved = '\n'.join(str(p) for p in result['mes_paths'].values())
                extra = ''
                if result['erp']:
                    erp = result['erp']
                    extra = (f'\n\nERP BOM: {erp["path"]}\n{erp["rows"]}건 / 수량 확인 {erp["missing_quantity"]}건 / 미등록 표시 {erp["missing_parts"]}건'
                             + ('\nERP DB가 없어 ERP 품목은 미등록 표시로 처리했습니다.' if not erp['db_used'] else ''))
                backup_note = '\n\nMES 전체 편집 구성과 엑셀 백업을 DB에 저장했습니다.' if result['mes'] else ''
                item_note = '\n품목정보의 미사용 → 사용 변경 셀은 노란색으로 표시했습니다.' if '품목정보' in sheets else ''
                messagebox.showinfo('저장 완료', f'{saved}{extra}{backup_note}{item_note}')
            except Exception as exc:
                messagebox.showerror('저장 실패', str(exc))
            finally:
                self.root.config(cursor='')

    def review_action(self, exclude):
        try:
            entries = self.review_tree.selection()
            if not entries:
                raise ValueError('아래 검토 목록에서 품목을 선택하세요. Ctrl/Shift로 여러 개 선택할 수 있습니다.')
            parent = self.selected() if self.tree.selection() else None
            if parent and parent.stage == MATERIAL:
                parent = self.project.get(parent.parent)
            if not exclude:
                db = self.database()
                for entry in entries:
                    record = next(r for r in self.project.review if r['id'] == entry)
                    part = record['node']['part']
                    target = self.project.get(record['active_id']) if record.get('active_id') else parent or self.project.primary_root()
                    accessory = self.project.accessory_context(target.id) if target else False
                    reason = item_block_reason(part, db, self.project.exclusions, accessory)
                    if reason:
                        raise ValueError(f'{part}: {reason}')
            self.remember()
            for entry in entries:
                record = next(r for r in self.project.review if r['id'] == entry)
                part = record['node']['part']
                self.project.resolve_review(entry, parent.id if parent else None, exclude)
                if exclude and self.remember_deletions.get():
                    self.project.exclusions[part] = 'MES BOM 차이 검토에서 사용자가 제외'
            self.refresh(parent.id if parent else None)
            self.inspect()
        except Exception as exc:
            messagebox.showerror('검토 반영 실패', str(exc))

    def manage_exclusions(self):
        try:
            window = tk.Toplevel(self.root)
            window.title('BOM 자동 구성 제외 품번')
            window.geometry('880x380')
            ttk.Label(window, text='같은 전체 품번에 전 모델 공통 적용. 하위 자품번은 별도 제외하지 않습니다. 저장 전 기억은 되돌리기로 취소할 수 있습니다.').pack(pady=6)
            tree = ttk.Treeview(window, columns=('part', 'reason', 'state'), show='headings', selectmode='extended')
            for key, label, width in [('part', '품번', 170), ('reason', '사유', 450), ('state', '상태', 140)]:
                tree.heading(key, text=label)
                tree.column(key, width=width)
            tree.pack(fill='both', expand=True)
            def refresh():
                tree.delete(*tree.get_children())
                stored = dict(saved_exclusions(self.db_path.get()))
                for part in sorted(set(stored) | set(self.project.exclusions)):
                    tree.insert('', 'end', iid=part, values=(part, self.project.exclusions.get(part, stored.get(part, '')),
                                                           'DB 저장됨' if part in stored else '엑셀 저장 대기'))
            def remove():
                try:
                    self.remember()
                    for part in tree.selection():
                        forget_exclusion(self.db_path.get(), part)
                        self.project.exclusions.pop(part, None)
                    self.database()
                    refresh()
                except Exception as exc:
                    messagebox.showerror('제외 해제 실패', str(exc))
            ttk.Button(window, text='선택 품번 제외 기억 해제 (품목 복원은 재불러오기)', command=remove).pack(pady=6)
            refresh()
        except Exception as exc:
            messagebox.showerror('제외 목록 조회 실패', str(exc))

    def detach_accessory(self):
        try:
            if not self.commit_pending():
                return
            node = self.selected()
            self.remember()
            self.project.make_accessory_root(node.id)
            self.refresh(node.id)
        except Exception as exc:
            messagebox.showwarning('분리 불가', str(exc))

    def open_backup(self):
        if not self.guard():
            return
        try:
            rows = list_backups(self.db_path.get())
            window = tk.Toplevel(self.root)
            window.title('DB 편집 백업 복원')
            window.geometry('1000x360')
            tree = ttk.Treeview(window, columns=('date', 'file', 'reference', 'status'), show='headings')
            for key, label in [('date', '저장 시각'), ('file', '파일'), ('reference', '참고 모델'), ('status', '저장 상태')]:
                tree.heading(key, text=label)
            tree.pack(fill='both', expand=True)
            for backup_id, date, filename, reference, status in rows:
                tree.insert('', 'end', iid=str(backup_id), values=(date, filename, reference, status))
            def restore():
                try:
                    if not tree.selection():
                        raise ValueError('백업을 선택하세요.')
                    project = load_backup(self.db_path.get(), int(tree.selection()[0]))
                    self.database()
                    self.project = project
                    self.undo_stack.clear()
                    self.dirty = False
                    self.refresh()
                    self.inspect()
                    window.destroy()
                except Exception as exc:
                    messagebox.showerror('복원 실패', str(exc))
            ttk.Button(window, text='선택 백업을 편집기로 열기', command=restore).pack(pady=5)
        except Exception as exc:
            messagebox.showerror('백업 조회 실패', str(exc))

    def default_filename(self, suffix):
        import re
        root = self.project.primary_root()
        if root is None:
            return suffix
        part = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', root.part).strip().rstrip('. ')
        return f'{part}_{suffix}' if part else suffix

    def save_draft(self):
        if not self.commit_pending():
            return
        target = filedialog.asksaveasfilename(title='MES 편집본 저장', defaultextension='.json', filetypes=[('편집본', '*.json')], initialfile=self.default_filename('MES_BOM_편집본.json'))
        if target:
            try:
                if self.project.source and Path(target).resolve() == Path(self.project.source).resolve():
                    raise ValueError('원본과 다른 파일로 저장하세요.')
                Path(target).write_text(self.project.to_json(), encoding='utf-8')
                self.dirty = False
            except Exception as exc:
                messagebox.showerror('편집본 저장 실패', str(exc))

    def load_draft(self):
        if not self.guard():
            return
        path = filedialog.askopenfilename(title='MES 편집본 열기', filetypes=[('편집본', '*.json')])
        if path:
            try:
                project = Project.from_json(Path(path).read_text(encoding='utf-8'))
                self.database()
                self.project = project
                self.undo_stack.clear()
                self.dirty = False
                self.refresh()
                self.inspect()
            except Exception as exc:
                messagebox.showerror('편집본 열기 실패', str(exc))


def main():
    root = tk.Tk()
    Editor(root)
    root.mainloop()


if __name__ == '__main__':
    main()
