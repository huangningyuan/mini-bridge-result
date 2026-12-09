import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from .formats import pinyin_key as _pinyin_key, declarer_by_board


class NewProjectDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.transient(parent)
        self.title('新建项目')
        self.result_dir = None
        self.transient(parent)
        self.grab_set()
        self.protocol('WM_DELETE_WINDOW', self._cancel)

        ttk.Label(self, text='父目录：').grid(row=0, column=0, padx=10, pady=10, sticky='w')
        self.parent_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.parent_var, width=45).grid(row=0, column=1, padx=5, pady=10)
        ttk.Button(self, text='浏览...', command=self._browse).grid(row=0, column=2, padx=5)

        ttk.Label(self, text='项目名称：').grid(row=1, column=0, padx=10, pady=5, sticky='w')
        self.name_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.name_var, width=45).grid(row=1, column=1, padx=5, pady=5)

        ttk.Label(self, text='创建路径：', foreground='gray').grid(row=2, column=0, padx=10, pady=5, sticky='w')
        self.preview_var = tk.StringVar(value='')
        ttk.Label(self, textvariable=self.preview_var, foreground='blue').grid(row=2, column=1, padx=5, pady=5, sticky='w')

        self.parent_var.trace_add('write', lambda *a: self._update_preview())
        self.name_var.trace_add('write', lambda *a: self._update_preview())

        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=3, column=0, columnspan=3, pady=15)
        ttk.Button(btn_frame, text='确定', command=self._confirm).pack(side='left', padx=10)
        ttk.Button(btn_frame, text='取消', command=self._cancel).pack(side='left', padx=10)

    def _update_preview(self):
        p = self.parent_var.get().strip()
        n = self.name_var.get().strip()
        if p and n:
            self.preview_var.set(os.path.join(p, n))
        elif p:
            self.preview_var.set('（请输入项目名称）')
        elif n:
            self.preview_var.set('（请选择父目录）')
        else:
            self.preview_var.set('')

    def _browse(self):
        path = filedialog.askdirectory(title='选择父目录')
        if path:
            self.parent_var.set(path)

    def _confirm(self):
        name = self.name_var.get().strip()
        parent = self.parent_var.get().strip()
        if not name:
            messagebox.showerror('错误', '请输入项目名称')
            return
        if not parent or not os.path.isdir(parent):
            messagebox.showerror('错误', '请选择有效的父目录')
            return
        full = os.path.join(parent, name)
        if os.path.exists(full):
            messagebox.showerror('错误', '目录已存在：\n' + full)
            return
        from . import project as project_module
        project_module.init_project(full)
        self.result_dir = full
        self.destroy()

    def _cancel(self):
        self.result_dir = None
        self.destroy()


class StudentManageDialog(tk.Toplevel):
    def __init__(self, parent, project_dir):
        super().__init__(parent)
        self.transient(parent)
        self.title('学生名单管理')
        self.geometry('700x500')
        self.project_dir = project_dir
        self.transient(parent)

        toolbar = ttk.Frame(self, padding=5)
        toolbar.pack(fill='x')
        ttk.Button(toolbar, text='添加学生', command=self._add).pack(side='left', padx=3)
        ttk.Button(toolbar, text='从Excel导入', command=self._import_excel).pack(side='left', padx=3)
        ttk.Button(toolbar, text='标记不活跃', command=self._deactivate).pack(side='left', padx=3)
        ttk.Button(toolbar, text='标记活跃', command=self._activate).pack(side='left', padx=3)
        ttk.Button(toolbar, text='删除', command=self._delete).pack(side='left', padx=3)

        cols = ('name', 'class', 'active')
        self.tree = ttk.Treeview(self, columns=cols, show='headings')
        self.tree.heading('name', text='姓名')
        self.tree.heading('class', text='班级')
        self.tree.heading('active', text='活跃')
        self.tree.column('name', width=120)
        self.tree.column('class', width=150)
        self.tree.column('active', width=80, anchor='center')
        self.tree.tag_configure('odd', background='#f5f5f5')
        self.tree.pack(fill='both', expand=True, padx=10, pady=5)

        self._refresh()

    def _refresh(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        from . import students as s
        for i, st in enumerate(s.load_students(self.project_dir)):
            status = '是' if st['active'] else '否'
            tag = 'odd' if i % 2 == 1 else 'even'
            self.tree.insert('', 'end', iid=st['name'],
                             values=(st['name'], st['class'], status), tags=(tag,))

    def _add(self):
        dlg = StudentInputDialog(self)
        self.wait_window(dlg)
        if dlg.name and dlg.class_name:
            try:
                from . import students as s
                s.add_student(self.project_dir, dlg.name, dlg.class_name)
                self._refresh()
            except ValueError as e:
                messagebox.showerror('错误', str(e))

    def _import_excel(self):
        path = filedialog.askopenfilename(title='选择Excel文件',
                                          filetypes=[('Excel', '*.xlsx'), ('所有文件', '*.*')])
        if not path:
            return
        from . import students as s
        try:
            added = s.import_from_excel(self.project_dir, path)
            messagebox.showinfo('完成', '导入了 %d 名学生' % added)
            self._refresh()
        except Exception as e:
            messagebox.showerror('错误', str(e))

    def _deactivate(self):
        self._toggle_active(False)

    def _activate(self):
        self._toggle_active(True)

    def _toggle_active(self, active):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning('提示', '请先选中学生')
            return
        from . import students as s
        for iid in sel:
            try:
                s.set_active(self.project_dir, iid, active)
            except ValueError:
                pass
        self._refresh()

    def _delete(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning('提示', '请先选中学生')
            return
        if not messagebox.askyesno('确认', '确定删除选中的 %d 名学生？' % len(sel)):
            return
        from . import students as s
        for iid in sel:
            try:
                s.delete_student(self.project_dir, iid, has_records=False)
            except ValueError as e:
                messagebox.showwarning('跳过', '%s - %s' % (iid, str(e)))
        self._refresh()


class StudentInputDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.transient(parent)
        self.title('添加学生')
        self.name = None
        self.class_name = None
        self.transient(parent)
        self.grab_set()
        self.protocol('WM_DELETE_WINDOW', self._cancel)

        ttk.Label(self, text='姓名：').grid(row=0, column=0, padx=10, pady=10, sticky='e')
        self.name_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.name_var, width=25).grid(row=0, column=1, padx=10, pady=10)

        ttk.Label(self, text='班级：').grid(row=1, column=0, padx=10, pady=5, sticky='e')
        self.class_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.class_var, width=25).grid(row=1, column=1, padx=10, pady=5)

        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=2, column=0, columnspan=2, pady=15)
        ttk.Button(btn_frame, text='确定', command=self._ok).pack(side='left', padx=10)
        ttk.Button(btn_frame, text='取消', command=self._cancel).pack(side='left', padx=10)

    def _ok(self):
        self.name = self.name_var.get().strip()
        self.class_name = self.class_var.get().strip()
        if not self.name:
            messagebox.showerror('错误', '请输入姓名')
            return
        self.destroy()

    def _cancel(self):
        self.name = None
        self.class_name = None
        self.destroy()


class SettingsDialog(tk.Toplevel):
    NT_OPTION_3_CHOICES = [
        ('02  攻连接段第二张（KT9→9）', '02'),
        ('01  攻连接段大牌领头（KT9→T）', '01'),
    ]
    NT_OPTION_5_CHOICES = [
        ('5a  长四（攻第四大）', '5a'),
        ('5b  长二四（有大牌攻四 / 无大牌攻二）', '5b'),
        ('5c  长三五（奇数攻最小 / 偶数攻第三大）', '5c'),
    ]
    TRUMP_OPTION_4_CHOICES = [
        ('02  攻连接段第二张', '02'),
        ('01  攻连接段大牌领头', '01'),
    ]
    TRUMP_OPTION_5_CHOICES = [
        ('5a  长三五（奇数攻最小 / 偶数攻第三大）', '5a'),
        ('5b  长四（攻第四大）', '5b'),
        ('5c  长二四（有大牌攻四 / 无大牌攻二）', '5c'),
    ]

    def __init__(self, parent, project_dir):
        super().__init__(parent)
        self.transient(parent)
        self.title('比赛设置')
        self.project_dir = project_dir
        self.transient(parent)
        self.grab_set()

        from . import project as p
        cfg = p.load_project_config(project_dir)

        ttk.Label(self, text='考察首引').grid(
            row=0, column=0, padx=10, pady=10, sticky='e')
        self.lead_var = tk.BooleanVar(value=cfg.get('track_opening_lead', False))
        ttk.Checkbutton(self, variable=self.lead_var).grid(row=0, column=1, padx=(10, 0), pady=10, sticky='w')

        ttk.Label(self, text='首引错误罚分').grid(
            row=1, column=0, padx=10, pady=5, sticky='e')
        self.lead_penalty_var = tk.IntVar(value=cfg.get('lead_penalty_imp', 1))
        penalty_frame = ttk.Frame(self)
        penalty_frame.grid(row=1, column=1, padx=10, pady=5, sticky='w')
        ttk.Entry(penalty_frame, textvariable=self.lead_penalty_var, width=6).pack(side='left')
        ttk.Label(penalty_frame, text='IMP / 次（0 = 不扣分）').pack(side='left', padx=5)

        lead_frame = ttk.LabelFrame(self, text='首引判罚规则', padding=8)
        lead_frame.grid(row=2, column=0, columnspan=2, padx=10, pady=(15, 5), sticky='ew')

        self._hint_vars = {}
        self._build_rule_combobox(lead_frame, '无将 · 大牌带领连接张',
                                  cfg.get('nt_option_3', '02'),
                                  self.NT_OPTION_3_CHOICES, row=0)
        self._build_rule_combobox(lead_frame, '无将 · 长套（四张以上）',
                                  cfg.get('nt_option_5', '5a'),
                                  self.NT_OPTION_5_CHOICES, row=1)
        self._build_rule_combobox(lead_frame, '有将 · 大牌带领连接张',
                                  cfg.get('trump_option_4', '02'),
                                  self.TRUMP_OPTION_4_CHOICES, row=2)
        self._build_rule_combobox(lead_frame, '有将 · 长套（四张以上）',
                                  cfg.get('trump_option_5', '5a'),
                                  self.TRUMP_OPTION_5_CHOICES, row=3)

        ttk.Label(self, text='（每场比赛的定约正确加分在成绩汇总 tab 里独立设置）', foreground='gray').grid(
            row=3, column=0, columnspan=2, padx=10, pady=10)

        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=4, column=0, columnspan=2, pady=10)
        ttk.Button(btn_frame, text='保存', command=self._save).pack(side='left', padx=10)
        ttk.Button(btn_frame, text='取消', command=self.destroy).pack(side='left', padx=10)

    def _build_rule_combobox(self, parent, label, value, choices, row):
        ttk.Label(parent, text=label).grid(row=row, column=0, padx=5, pady=4, sticky='e')
        display_vals = [c[0] for c in choices]
        code_to_display = {c[1]: c[0] for c in choices}
        display = code_to_display.get(value, display_vals[0])
        combo = ttk.Combobox(parent, values=display_vals, state='readonly', width=45)
        combo.set(display)
        combo.grid(row=row, column=1, padx=5, pady=4, sticky='w')
        hint_var = tk.StringVar()
        hint_label = ttk.Label(parent, textvariable=hint_var, foreground='gray')
        hint_label.grid(row=row, column=2, padx=5, pady=4, sticky='w')
        if '无将' in label and '大牌带领' in label:
            key = 'nt_option_3'
        elif '无将' in label and '长套' in label:
            key = 'nt_option_5'
        elif '有将' in label and '大牌带领' in label:
            key = 'trump_option_4'
        else:
            key = 'trump_option_5'
        setattr(self, f'_combo_{key}', combo)
        self._hint_vars[key] = hint_var
        hint_var.set(display.split('  ', 1)[1] if '  ' in display else '')

        def _on_change(*a, _combo=combo, _hint=hint_var, _choices=choices):
            _val = _combo.get()
            for _label, _code in _choices:
                if _label.startswith(_val):
                    _hint.set(_label.split('  ', 1)[1] if '  ' in _label else '')
                    break
        combo.bind('<<ComboboxSelected>>', _on_change)

    def _resolve_code(self, combo, choices):
        val = combo.get()
        for label, code in choices:
            if label.startswith(val):
                return code
        return choices[0][1]

    def _save(self):
        from . import project as p
        cfg = p.load_project_config(self.project_dir)
        cfg['track_opening_lead'] = self.lead_var.get()
        cfg['lead_penalty_imp'] = self.lead_penalty_var.get()
        cfg['nt_option_3'] = self._resolve_code(self._combo_nt_option_3, self.NT_OPTION_3_CHOICES)
        cfg['nt_option_5'] = self._resolve_code(self._combo_nt_option_5, self.NT_OPTION_5_CHOICES)
        cfg['trump_option_4'] = self._resolve_code(self._combo_trump_option_4, self.TRUMP_OPTION_4_CHOICES)
        cfg['trump_option_5'] = self._resolve_code(self._combo_trump_option_5, self.TRUMP_OPTION_5_CHOICES)
        p.save_project_config(self.project_dir, cfg)
        self.destroy()


class NewMatchDialog(tk.Toplevel):
    def __init__(self, parent, project_dir, on_created=None):
        super().__init__(parent)
        self.transient(parent)
        self.title('新建比赛')
        self.project_dir = project_dir
        self.on_created = on_created
        self.transient(parent)
        self.grab_set()

        from . import project as p
        next_num = p.get_next_match_number(project_dir)
        bonus_val = p.get_last_match_bonus(project_dir)

        ttk.Label(self, text='场次编号：').grid(row=0, column=0, padx=10, pady=10, sticky='e')
        self.num_var = tk.IntVar(value=next_num)
        ttk.Entry(self, textvariable=self.num_var, width=10).grid(row=0, column=1, padx=10, pady=10, sticky='w')

        ttk.Label(self, text='定约正确加分：').grid(row=1, column=0, padx=10, pady=5, sticky='e')
        self.bonus_var = tk.IntVar(value=bonus_val)
        ttk.Entry(self, textvariable=self.bonus_var, width=10).grid(row=1, column=1, padx=10, pady=5, sticky='w')
        ttk.Label(self, text='IMP/次', foreground='gray').grid(row=1, column=2, padx=5, pady=5, sticky='w')
        if bonus_val != 3:
            ttk.Label(self, text='（从上一场比赛读取）', foreground='blue').grid(
                row=1, column=3, padx=5, pady=5, sticky='w')

        ttk.Label(self, text='（牌数和桌数在编辑界面中动态添加）', foreground='gray').grid(
            row=2, column=0, columnspan=4, padx=10, pady=5)

        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=3, column=0, columnspan=4, pady=15)
        ttk.Button(btn_frame, text='确定', command=self._ok).pack(side='left', padx=10)
        ttk.Button(btn_frame, text='取消', command=self._cancel).pack(side='left', padx=10)

    def _ok(self):
        number = self.num_var.get()
        if number <= 0:
            messagebox.showerror('错误', '场次编号必须大于0')
            return
        from . import project as p
        from openpyxl import load_workbook
        p.create_match_file(self.project_dir, number, 0, 0)
        match_path = p.get_match_path(self.project_dir, number)
        wb = load_workbook(match_path)
        p.save_match_bonus_to_sheet(wb, self.bonus_var.get())
        wb.save(match_path)
        if self.on_created:
            self.on_created()
        self.destroy()

    def _cancel(self):
        self.destroy()

class BatchStandardDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.transient(parent)
        self.title('批量填充标准结果')
        self.results = {}
        self.transient(parent)
        self.grab_set()

        ttk.Label(self, text='按行输入，格式: 牌号 标准结果\n例如: 1 N1C+1').pack(padx=15, pady=10, anchor='w')

        text_frame = ttk.Frame(self)
        text_frame.pack(padx=15, pady=5, fill='both', expand=True)

        self.text = tk.Text(text_frame, height=10, width=50)
        self.text.pack(side='left', fill='both', expand=True)
        scroll = ttk.Scrollbar(text_frame, orient='vertical', command=self.text.yview)
        self.text.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')

        btn_frame = ttk.Frame(self)
        btn_frame.pack(pady=15)
        ttk.Button(btn_frame, text='确定', command=self._ok).pack(side='left', padx=10)
        ttk.Button(btn_frame, text='取消', command=self.destroy).pack(side='left', padx=10)

    def _ok(self):
        for line in self.text.get('1.0', 'end').strip().split('\n'):
            line = line.strip()
            if not line:
                continue
            parts = line.split(None, 1)
            if len(parts) == 2:
                try:
                    board = int(parts[0])
                    self.results[board] = parts[1]
                except ValueError:
                    pass
        self.destroy()


class TableRosterDialog(tk.Toplevel):
    PARTNER_MAP = {'N': 'S', 'S': 'N', 'E': 'W', 'W': 'E'}

    def __init__(self, parent, project_dir, table_num, existing_data, boards_count):
        super().__init__(parent)
        self.transient(parent)
        self.title('桌%d - 名单编辑' % table_num)
        self.result = None
        self.table_num = table_num
        self.project_dir = project_dir
        self.transient(parent)
        self.grab_set()

        self.all_students = self._get_students()
        self.active_partners = self._load_active_partners()

        current = None
        for t in existing_data.get('tables', []):
            if t['table_num'] == table_num:
                current = t
                break

        self._occupied_names = set()
        for t in existing_data.get('tables', []):
            if t['table_num'] == table_num:
                continue
            for key in ('north', 'south', 'east', 'west'):
                v = (t.get(key) or '').strip()
                if v:
                    self._occupied_names.add(v)

        ttk.Label(self, text='桌 %d' % table_num, font=('', 12, 'bold')).grid(
            row=0, column=0, columnspan=4, pady=10)

        pos_labels = [('N', '北'), ('S', '南'), ('E', '东'), ('W', '西')]
        field_map = {'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}

        self.vars = {}
        self.cbs = {}
        for i, (pos, label) in enumerate(pos_labels):
            ttk.Label(self, text=label).grid(row=1+i, column=0, padx=10, pady=5, sticky='e')
            initial = (current or {}).get(field_map[pos], '') or ''
            var = tk.StringVar(value=initial)
            self.vars[pos] = var
            cb = ttk.Combobox(self, textvariable=var, width=20)
            cb.grid(row=1+i, column=1, columnspan=3, padx=10, pady=5, sticky='w')
            self.cbs[pos] = cb
            var.trace_add('write', lambda *_: self._refresh_all_values())

        self._refresh_all_values()

        self.three_var = tk.BooleanVar(value=bool((current or {}).get('three_person')))
        ttk.Checkbutton(self, text='三人桌（留空空位=明手位置）', variable=self.three_var,
                        command=self._toggle_start_board).grid(
            row=5, column=0, columnspan=4, padx=10, pady=10, sticky='w')

        self._start_row_widgets = [
            ttk.Label(self, text='起始牌号:'),
            tk.StringVar(value=str((current or {}).get('start_board', '1'))),
            None,
            ttk.Label(self, text='（三人桌必须填，表示这桌第一副拿到的牌号）', foreground='gray'),
        ]
        self.start_var = self._start_row_widgets[1]

        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=7, column=0, columnspan=4, pady=20)
        ttk.Button(btn_frame, text='确定', command=self._ok).pack(side='left', padx=10)
        ttk.Button(btn_frame, text='取消', command=self.destroy).pack(side='left', padx=10)

        self._toggle_start_board()

    def _get_students(self):
        from . import students as s
        names = [st['name'] for st in s.load_students(self.project_dir) if st.get('active', True)]
        names.sort(key=_pinyin_key)
        return names

    def _load_active_partners(self):
        from .project import get_score_summary_path
        import os as _os
        path = get_score_summary_path(self.project_dir)
        if not _os.path.exists(path):
            return {}
        try:
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True, data_only=True)
            if '课堂打牌' not in wb.sheetnames:
                wb.close()
                return {}
            ws = wb['课堂打牌']
            partners = {}
            for r in ws.iter_rows(min_row=2, values_only=True):
                p1, p2, avg = r[1], r[2], r[3]
                if p1 and p2 and avg is not None:
                    partners.setdefault(str(p1), str(p2))
                    partners.setdefault(str(p2), str(p1))
            wb.close()
            return partners
        except Exception:
            return {}

    def _toggle_start_board(self):
        show = self.three_var.get()
        lbl, var, _, hint = self._start_row_widgets
        if show:
            lbl.grid(row=6, column=0, padx=10, pady=5, sticky='e')
            if self._start_row_widgets[2] is None:
                self._start_row_widgets[2] = ttk.Entry(self, textvariable=var, width=8)
            self._start_row_widgets[2].grid(row=6, column=1, sticky='w')
            hint.grid(row=6, column=2, columnspan=2, sticky='w')
        else:
            lbl.grid_remove()
            if self._start_row_widgets[2] is not None:
                self._start_row_widgets[2].grid_remove()
            hint.grid_remove()

    def _refresh_all_values(self):
        for pos in ('N', 'S', 'E', 'W'):
            current_val = self.vars[pos].get().strip()
            options = self._build_options(pos)
            if current_val and current_val not in options:
                options = [current_val] + options
            self.cbs[pos]['values'] = options

    def _build_options(self, pos):
        others = []
        for other_pos in ('N', 'S', 'E', 'W'):
            if other_pos != pos:
                v = self.vars[other_pos].get().strip()
                if v:
                    others.append(v)
        current_val = self.vars[pos].get().strip()
        excluded = set(others) | self._occupied_names

        partner_pos = self.PARTNER_MAP[pos]
        partner_val = self.vars[partner_pos].get().strip()

        options = []
        if partner_val and partner_val in self.active_partners:
            suggested = self.active_partners[partner_val]
            if suggested not in excluded and suggested != current_val:
                options.append(suggested)

        remaining = [s for s in self.all_students
                     if s not in excluded and s not in options]
        options.extend(remaining)
        if current_val and current_val not in options:
            options.insert(0, current_val)
        return [''] + options

    def _ok(self):
        self.result = {
            'north': self.vars['N'].get().strip(),
            'south': self.vars['S'].get().strip(),
            'east': self.vars['E'].get().strip(),
            'west': self.vars['W'].get().strip(),
            'three_person': self.three_var.get(),
            'start_board': self.start_var.get().strip(),
        }
        self.destroy()


class BoardEntryDialog(tk.Toplevel):
    def __init__(self, parent, board_num, match_data, table_num, standard_vars):
        super().__init__(parent)
        self.transient(parent)
        self.title('桌%d - 第 %d 副' % (table_num, board_num))
        self.result = None
        self.transient(parent)
        self.grab_set()

        row_data = match_data['boards'].get(board_num, {}).get('table_rows', {}).get(table_num, {})
        ci = row_data.get('contract_input', '') or ''
        declarer = ci[0] if ci and ci[0] in 'NESW' else declarer_by_board(board_num)

        ttk.Label(self, text='牌号: %d  庄家: %s' % (board_num, declarer),
                  font=('', 11, 'bold')).grid(row=0, column=0, columnspan=3, padx=15, pady=10, sticky='w')

        ttk.Label(self, text='定约和结果(如 N4H+2):').grid(row=1, column=0, padx=15, pady=5, sticky='e')
        self.contract_var = tk.StringVar(value=ci)
        ttk.Entry(self, textvariable=self.contract_var, width=20).grid(row=1, column=1, sticky='w')

        ttk.Label(self, text='首引牌张:').grid(row=2, column=0, padx=15, pady=5, sticky='e')
        self.lead_var = tk.StringVar(value=str(row_data.get('lead', '') or ''))
        ttk.Entry(self, textvariable=self.lead_var, width=15).grid(row=2, column=1, sticky='w')

        cur_lok = row_data.get('lead_ok')
        self.lead_ok_var = tk.StringVar(value=cur_lok or '')
        lead_row = ttk.Frame(self)
        lead_row.grid(row=3, column=0, columnspan=3, padx=15, pady=5, sticky='w')
        ttk.Label(lead_row, text='首引检查:').pack(side='left', padx=(0, 5))
        for val, label, color in [('', '不检查', 'black'), ('ok', '✓正确', '#008800'),
                                  ('err', '✗错误', '#cc0000'), ('bad_hand', '手外', '#cc6600')]:
            rb = ttk.Radiobutton(lead_row, text=label, variable=self.lead_ok_var, value=val)
            rb.pack(side='left', padx=4)

        ttk.Label(self, text='备注:').grid(row=4, column=0, padx=15, pady=5, sticky='e')
        self.remark_var = tk.StringVar(value=str(row_data.get('remark', '') or ''))
        ttk.Entry(self, textvariable=self.remark_var, width=30).grid(row=4, column=1, sticky='w')

        std_text = standard_vars.get(board_num, tk.StringVar()).get()
        ttk.Label(self, text='当前标准结果: %s  (实际得分自动根据定约计算)' % (std_text or '(未录入)'),
                  foreground='gray').grid(row=5, column=0, columnspan=2, padx=15, pady=10, sticky='w')

        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=6, column=0, columnspan=3, pady=20)
        ttk.Button(btn_frame, text='确定', command=self._ok).pack(side='left', padx=10)
        ttk.Button(btn_frame, text='取消', command=self.destroy).pack(side='left', padx=10)

    def _ok(self):
        lok = self.lead_ok_var.get().strip() or None
        self.result = {
            'contract_input': self.contract_var.get().strip(),
            'lead': self.lead_var.get().strip(),
            'lead_ok': lok,
            'remark': self.remark_var.get().strip(),
        }
        self.destroy()


class SeatingAutoDialog(tk.Toplevel):
    def __init__(self, parent, pairs, tables_count, all_students, reload_callback=None):
        super().__init__(parent)
        self.transient(parent)
        self.title('自动填写座位 - 搭档排序')
        self.result = None
        self.transient(parent)
        self.grab_set()
        self.tables_count = tables_count
        self.all_students = all_students
        self.reload_callback = reload_callback

        self.pairs = []
        for p in pairs:
            self.pairs.append({
                'p1': str(p['p1']),
                'p2': str(p['p2']),
                'avg': float(p.get('avg', 10.0)),
            })

        top = ttk.Frame(self, padding=10)
        top.pack(fill='x')
        ttk.Label(top, text='从汇总成绩读取活跃搭档，可手动调整顺序，确定后按蛇形自动排进各桌',
                  foreground='gray', wraplength=450, justify='left').pack(anchor='w')

        btn_top = ttk.Frame(self, padding=(10, 0))
        btn_top.pack(fill='x', pady=(5, 5))
        ttk.Button(btn_top, text='添加新搭档', command=self._add_pair).pack(side='left', padx=3)
        ttk.Button(btn_top, text='交换所有搭档位置', command=self._swap_all).pack(side='left', padx=3)
        ttk.Button(btn_top, text='按平均VP降序', command=self._sort_by_avg).pack(side='left', padx=3)
        ttk.Button(btn_top, text='清空所有', command=self._clear_all).pack(side='left', padx=3)
        self.reload_btn = ttk.Button(btn_top, text='从汇总表加载', command=self._reload_from_summary)
        self.reload_btn.pack(side='left', padx=3)
        if not self.reload_callback:
            self.reload_btn.config(state='disabled')

        cols = ('idx', 'p1', 'p2', 'avg')
        tree_frame = ttk.Frame(self, padding=10)
        tree_frame.pack(fill='both', expand=True)

        tree = ttk.Treeview(tree_frame, columns=cols, show='headings', height=15)
        for c, t, w, a in [
            ('idx', '#', 40, 'center'),
            ('p1', '搭档1', 120, 'center'),
            ('p2', '搭档2', 120, 'center'),
            ('avg', '平均VP', 80, 'center'),
        ]:
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor=a)
        tree.tag_configure('odd', background='#f5f5f5')
        tree.pack(side='left', fill='both', expand=True)
        self.tree = tree

        self.tip_label = ttk.Label(self, text='', foreground='gray', padding=10)
        self.tip_label.pack(anchor='w')

        self._render_rows()

        row_btns = ttk.Frame(self, padding=(10, 0))
        row_btns.pack(fill='x', pady=5)
        ttk.Button(row_btns, text='上移', command=lambda: self._move(-1)).pack(side='left', padx=3)
        ttk.Button(row_btns, text='下移', command=lambda: self._move(1)).pack(side='left', padx=3)
        ttk.Button(row_btns, text='删除', command=self._delete_selected).pack(side='left', padx=3)

        bottom = ttk.Frame(self, padding=10)
        bottom.pack(fill='x')
        ttk.Button(bottom, text='确定 - 蛇形排座位', command=self._ok).pack(side='right', padx=5)
        ttk.Button(bottom, text='取消', command=self.destroy).pack(side='right', padx=5)

    def _format_tip(self):
        total = len(self.pairs)
        tables_needed = (total + 1) // 2
        snake = '、'.join(self._snake_preview(min(total, 8)))
        extra = ''
        if total > 8:
            extra = ' ...'
        return f'共 {total} 个搭档对，需要 {tables_needed} 桌。\n蛇形预览（前几桌）：{snake}{extra}'

    def _snake_preview(self, n):
        if n <= 0:
            return []
        preview = []
        for idx in range(0, n, 2):
            p1_name = self.pairs[idx]['p1'] if idx < len(self.pairs) else '-'
            p2_name = self.pairs[idx + 1]['p1'] if idx + 1 < len(self.pairs) else '(空)'
            table_idx = idx // 2
            if table_idx % 2 == 0:
                preview.append(f'桌{table_idx + 1}: {p1_name}NS vs {p2_name}EW')
            else:
                preview.append(f'桌{table_idx + 1}: {p2_name}NS vs {p1_name}EW')
        return preview

    def _render_rows(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for i, p in enumerate(self.pairs):
            tag = 'odd' if i % 2 == 1 else 'even'
            self.tree.insert('', 'end', iid=str(i),
                             values=(i + 1, p['p1'], p['p2'], f"{p['avg']:.2f}"),
                             tags=(tag,))
        self.tip_label.config(text=self._format_tip())

    def _sort_by_avg(self):
        self.pairs.sort(key=lambda x: -x['avg'])
        self._render_rows()

    def _swap_all(self):
        for p in self.pairs:
            p['p1'], p['p2'] = p['p2'], p['p1']
        self._render_rows()

    def _add_pair(self):
        if not self.all_students:
            messagebox.showwarning('提示', '没有活跃学生，无法添加新搭档')
            return
        used = set()
        for p in self.pairs:
            used.add(p['p1'])
            used.add(p['p2'])
        available = [s for s in self.all_students if s not in used]
        if len(available) < 2:
            messagebox.showwarning('提示', f'只有 {len(available)} 个未搭档的学生，无法组成新搭档')
            return
        dlg = AddPartnerDialog(self, available, len(available))
        self.wait_window(dlg)
        if dlg.result:
            self.pairs.append({
                'p1': dlg.result['p1'],
                'p2': dlg.result['p2'],
                'avg': 10.0,
            })
            self._render_rows()

    def _move(self, delta):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        new_idx = idx + delta
        if new_idx < 0 or new_idx >= len(self.pairs):
            return
        self.pairs[idx], self.pairs[new_idx] = self.pairs[new_idx], self.pairs[idx]
        self._render_rows()
        self.tree.selection_set(str(new_idx))

    def _delete_selected(self):
        sel = self.tree.selection()
        if not sel:
            return
        indices = sorted([int(iid) for iid in sel], reverse=True)
        for idx in indices:
            del self.pairs[idx]
        self._render_rows()

    def _clear_all(self):
        if not self.pairs:
            return
        if not messagebox.askyesno('确认', f'确定清空全部 {len(self.pairs)} 个搭档对？'):
            return
        self.pairs = []
        self._render_rows()

    def _reload_from_summary(self):
        if not self.reload_callback:
            return
        new_pairs = self.reload_callback()
        if not new_pairs:
            messagebox.showinfo('提示', '汇总表中没有活跃搭档')
            return
        self.pairs = [dict(p) for p in new_pairs]
        self._render_rows()

    def _ok(self):
        if len(self.pairs) < 2:
            messagebox.showwarning('提示', '至少需要 2 个搭档对才能排座位')
            return
        self.result = [dict(p) for p in self.pairs]
        self.destroy()


class AddPartnerDialog(tk.Toplevel):
    def __init__(self, parent, available_students, available_count):
        super().__init__(parent)
        self.transient(parent)
        self.title('添加新搭档')
        self.result = None
        self.transient(parent)
        self.grab_set()
        self._parent = parent

        ttk.Label(self, text=f'还有 {available_count} 个未搭档的学生，从中选择两人组成新搭档',
                  foreground='gray').grid(row=0, column=0, columnspan=2, padx=10, pady=(10, 5))

        ttk.Label(self, text='搭档 1').grid(row=1, column=0, padx=10, pady=10, sticky='e')
        self.cb1 = ttk.Combobox(self, values=available_students, width=15)
        self.cb1.grid(row=1, column=1, padx=5, pady=10)

        ttk.Label(self, text='搭档 2').grid(row=2, column=0, padx=10, pady=10, sticky='e')
        self.cb2 = ttk.Combobox(self, values=available_students, width=15)
        self.cb2.grid(row=2, column=1, padx=5, pady=10)

        self.avg_var = tk.StringVar(value='10.0')
        ttk.Label(self, text='平均VP').grid(row=3, column=0, padx=10, pady=10, sticky='e')
        ttk.Entry(self, textvariable=self.avg_var, width=15).grid(row=3, column=1, padx=5, pady=10)

        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=4, column=0, columnspan=2, pady=15)
        ttk.Button(btn_frame, text='确定', command=self._ok).pack(side='left', padx=10)
        ttk.Button(btn_frame, text='取消', command=self.destroy).pack(side='left', padx=10)

        self._center()

    def _center(self):
        self.update_idletasks()
        w = self.winfo_width()
        h = self.winfo_height()
        p = self._parent
        x = p.winfo_rootx() + (p.winfo_width() - w) // 2
        y = p.winfo_rooty() + (p.winfo_height() - h) // 2
        self.geometry(f'+{x}+{y}')

    def _ok(self):
        p1 = self.cb1.get().strip()
        p2 = self.cb2.get().strip()
        if not p1 or not p2:
            messagebox.showwarning('提示', '请填写两个搭档的姓名')
            return
        if p1 == p2:
            messagebox.showwarning('提示', '两个搭档不能是同一人')
            return
        try:
            avg = float(self.avg_var.get().strip() or '10.0')
        except ValueError:
            avg = 10.0
        self.result = {'p1': p1, 'p2': p2, 'avg': avg}
        self.destroy()