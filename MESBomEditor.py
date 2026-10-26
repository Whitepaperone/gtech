"""실행: python MESBomEditor.py — MES 업로드 예정 BOM 편집기."""
from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import uuid

from MESBomModel import (DEFAULT_DB, FINISH, TANK, CORE, MATERIAL, ACCESSORY, ROUTES, TANK_WAREHOUSES, ISSUE_WAREHOUSES,
                         Node, Project, build_project, configure_node, export_xlsx, output_tables,
                         read_db, source_items, list_backups, load_backup)


class Editor:
    def __init__(self, root):
        self.root, self.project, self.db = root, Project(), None
        self.undo_stack = []
        self.drag_id = None
        self.dirty = False
        self.db_path = tk.StringVar(value=str(DEFAULT_DB))
        self.kind = tk.StringVar(value='PDM')
        self.sheet = tk.StringVar()
        self.tank_warehouse = tk.StringVar(value=TANK_WAREHOUSES[0])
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
        actions = ttk.Frame(root, padding=(10, 0, 10, 8))
        actions.pack(fill='x')
        for label, command in [('되돌리기', self.undo), ('품목 추가', self.add), ('구성 검사', self.inspect), ('MES 엑셀 저장 (2시트)', self.export)]:
            ttk.Button(actions, text=label, command=command).pack(side='left', padx=3)
        ttk.Label(actions, text='TANK → 완성조립 출고창고').pack(side='left', padx=(18, 4))
        ttk.Combobox(actions, textvariable=self.tank_warehouse, values=TANK_WAREHOUSES, state='readonly', width=25).pack(side='left')
        ttk.Button(actions, text='모든 TANK에 적용', command=self.apply_tank_warehouse).pack(side='left', padx=4)
        ttk.Label(root, text='드래그: 이동할 상위 품목에 놓기   ·   우클릭: 삭제 / 중간 ASSY 생략   ·   수량은 이동·생략 시 곱하지 않습니다.', padding=(12, 4)).pack(anchor='w')
        panes = ttk.Panedwindow(root, orient='horizontal')
        panes.pack(fill='both', expand=True, padx=10, pady=6)
        left, right = ttk.Frame(panes), ttk.Frame(panes, padding=10)
        panes.add(left, weight=4)
        panes.add(right, weight=2)
        columns = ('stage', 'name', 'quantity', 'unit', 'route', 'issue')
        self.tree = ttk.Treeview(left, columns=columns, selectmode='browse')
        self.tree.heading('#0', text='품번 / 구성')
        self.tree.column('#0', width=210, minwidth=140)
        for key, title, width in [('stage', '단계', 75), ('name', '품명', 180), ('quantity', '소진수량', 70),
                                  ('unit', '단위', 50), ('route', '경로코드', 165), ('issue', '출고창고', 160)]:
            self.tree.heading(key, text=title)
            self.tree.column(key, width=width, minwidth=45)
        yscroll, xscroll = ttk.Scrollbar(left, orient='vertical', command=self.tree.yview), ttk.Scrollbar(left, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        yscroll.grid(row=0, column=1, sticky='ns')
        xscroll.grid(row=1, column=0, sticky='ew')
        left.rowconfigure(0, weight=1)
        left.columnconfigure(0, weight=1)
        self.tree.tag_configure(FINISH, background='#dfeaf4')
        self.tree.tag_configure(TANK, background='#e4f0e6')
        self.tree.tag_configure(CORE, background='#fff0d7')
        self.tree.tag_configure(ACCESSORY, background='#eee4fa')
        self.tree.bind('<<TreeviewSelect>>', self.select)
        self.tree.bind('<ButtonPress-1>', self.drag_start, add='+')
        self.tree.bind('<ButtonRelease-1>', self.drop, add='+')
        self.tree.bind('<Button-3>', self.context)
        self.tree.bind('<Delete>', lambda e: self.delete())
        self.fields = {}
        fields = ['part', 'name', 'stage', 'quantity', 'unit', 'route', 'receipt', 'issue']
        labels = ['품번', '품명', '단계', '소진수량', '단위', '경로코드', '입고창고', '출고창고']
        for i, (key, label) in enumerate(zip(fields, labels)):
            ttk.Label(right, text=label).grid(row=i * 2, column=0, sticky='w', pady=(4, 0))
            var = tk.StringVar()
            self.fields[key] = var
            if key == 'stage':
                widget = ttk.Combobox(right, textvariable=var, values=(FINISH, TANK, CORE, ACCESSORY, MATERIAL), state='readonly')
                widget.bind('<<ComboboxSelected>>', self.stage_changed)
            elif key == 'unit':
                widget = ttk.Combobox(right, textvariable=var, values=('EA', 'kg'), state='readonly')
            elif key in ('route', 'receipt', 'issue'):
                widget = ttk.Combobox(right, textvariable=var)
                setattr(self, key + '_widget', widget)
            else:
                widget = ttk.Entry(right, textvariable=var)
            widget.grid(row=i * 2 + 1, column=0, sticky='ew')
        right.columnconfigure(0, weight=1)
        ttk.Button(right, text='선택 품목에 수정 적용', command=self.apply).grid(row=16, column=0, sticky='ew', pady=12)
        ttk.Button(right, text='DB 기준 경로·창고 다시 제안', command=self.suggest).grid(row=17, column=0, sticky='ew')
        self.detail = tk.Text(right, height=6, wrap='word', state='disabled', background='#f3f5f7')
        self.detail.grid(row=18, column=0, sticky='nsew', pady=10)
        right.rowconfigure(18, weight=1)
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
            pending = any(var.get().strip() != getattr(node, key) for key, var in self.fields.items())
        return not (self.dirty or pending) or messagebox.askyesno('편집 내용', '저장하지 않은 편집 내용이 있습니다. 계속할까요?')

    def close(self):
        if self.guard():
            self.root.destroy()

    def choose_db(self):
        path = filedialog.askopenfilename(title='MES DB 선택', filetypes=[('SQLite', '*.db')])
        if path:
            self.db_path.set(path)
            self.db = None

    def database(self):
        # 검사/저장 시에도 최신 DB 상태를 읽는다. DB 파일에는 쓰지 않는다.
        self.db = read_db(self.db_path.get())
        return self.db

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
                self.tree.insert(parent or '', 'end', iid=n.id, text=n.part, open=True,
                                 values=(n.stage, n.name, n.quantity, n.unit, n.route, n.issue), tags=(n.stage,))
                insert(n.id)
        insert(None)
        self.review_tree.delete(*self.review_tree.get_children())
        for r in self.project.review:
            n = r['node']
            self.review_tree.insert('', 'end', iid=r['id'], values=(n['part'], n['name'], n['quantity'], r['reason'], r.get('decision', '미검토')))
        if selected and self.tree.exists(selected):
            self.tree.selection_set(selected)
            self.tree.see(selected)
        self.status.set(f'완성조립 / TANK / CORE / ACCESSORY SET  ·  전체 {len(self.project.nodes)}품목 / 차이 검토 {len(self.project.review)}건 / 원본 생략·제외 {len(self.project.omitted)}건')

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
            if stage in (FINISH, ACCESSORY):
                self.fields['receipt'].set('출하창고')
            elif stage in (TANK, CORE):
                self.fields['receipt'].set('현장창고')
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
            if node.parent is None and self.fields['stage'].get() not in (FINISH, ACCESSORY):
                raise ValueError('0레벨은 완성조립이어야 합니다.')
            if node.parent and self.fields['stage'].get() == FINISH:
                raise ValueError('완성조립은 0레벨에만 둘 수 있습니다.')
            self.remember()
            for key, var in self.fields.items():
                setattr(node, key, var.get().strip())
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
            if any(var.get().strip() != getattr(node, key) for key, var in self.fields.items()):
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

    def drag_start(self, event):
        self.drag_id = self.tree.identify_row(event.y)

    def drop(self, event):
        target = self.tree.identify_row(event.y)
        node_id, self.drag_id = self.drag_id, None
        if node_id and target and node_id != target:
            try:
                before = self.project.to_json()
                self.project.move(node_id, target)
                self.undo_stack.append(before)
                self.dirty = True
                self.refresh(node_id)
            except Exception as exc:
                messagebox.showwarning('이동 불가', str(exc))

    def context(self, event):
        node_id = self.tree.identify_row(event.y)
        if not node_id:
            return
        self.tree.selection_set(node_id)
        menu = tk.Menu(self.root, tearoff=False)
        menu.add_command(label='품목 삭제 (하위 포함)', command=self.delete)
        menu.add_command(label='이 품목만 생략 (하위 유지, 수량 그대로)', command=lambda: self.delete(True))
        menu.add_command(label='ACCESSORY SET 별도 구성으로 분리', command=self.detach_accessory)
        menu.tk_popup(event.x_root, event.y_root)

    def delete(self, promote=False):
        try:
            node = self.selected()
            if node.parent is None and node.stage != ACCESSORY:
                raise ValueError('완성품 루트는 삭제할 수 없습니다.')
            self.remember()
            self.project.delete(node.id, promote)
            self.refresh()
        except Exception as exc:
            messagebox.showwarning('삭제 불가', str(exc))

    def add(self):
        try:
            parent = self.selected()
            if parent.stage == MATERIAL:
                parent = self.project.get(parent.parent)
            part = simpledialog.askstring('품목 추가', '추가할 품번', parent=self.root)
            if not part or not part.strip():
                return
            db = self.database()
            info = db['items'].get(part.strip(), {})
            if info.get('use_status') == '미사용' or part.strip() in db['excluded']:
                raise ValueError('MES 미사용/제외 품번입니다.')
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
        errors, warnings = self.inspect()
        if errors:
            messagebox.showwarning('저장 전 수정 필요', '\n'.join(errors[:15]))
            return
        if warnings and not messagebox.askyesno('자동 분류 검토', f'검토사항 {len(warnings)}건이 있습니다. 하단 내용을 확인했고 현재 구성으로 저장할까요?'):
            return
        target = filedialog.asksaveasfilename(title='MES 업로드용 두 시트 저장', defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')], initialfile=self.default_filename('MES_BOM_업로드.xlsx'))
        if target:
            try:
                routes, bom, _ = export_xlsx(self.project, self.db, target, backup_db=self.db_path.get())
                messagebox.showinfo('저장 완료', f'경로유형정보 {routes}건 / BOM정보 {bom}건\n{target}\n\n편집 구성과 엑셀 원본을 DB에 자동 백업했습니다. MES 확인 경로/BOM은 변경하지 않았습니다.')
            except Exception as exc:
                messagebox.showerror('저장 실패', str(exc))

    def review_action(self, exclude):
        try:
            entries = self.review_tree.selection()
            if not entries:
                raise ValueError('아래 검토 목록에서 품목을 선택하세요. Ctrl/Shift로 여러 개 선택할 수 있습니다.')
            parent = self.selected() if self.tree.selection() else None
            if parent and parent.stage == MATERIAL:
                parent = self.project.get(parent.parent)
            self.remember()
            for entry in entries:
                self.project.resolve_review(entry, parent.id if parent else None, exclude)
            self.refresh(parent.id if parent else None)
            self.inspect()
        except Exception as exc:
            messagebox.showerror('검토 반영 실패', str(exc))

    def detach_accessory(self):
        try:
            node = self.selected()
            if node.stage != ACCESSORY:
                raise ValueError('ACCESSORY SET 품목을 선택하세요.')
            self.remember()
            node.parent = None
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
        root = next((n for n in self.project.nodes if n.stage == FINISH and n.parent is None), None)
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
