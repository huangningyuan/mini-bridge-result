import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox


class NewProjectDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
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
    def __init__(self, parent, project_dir):
        super().__init__(parent)
        self.title('比赛设置')
        self.project_dir = project_dir
        self.transient(parent)
        self.grab_set()

        from . import project as p
        cfg = p.load_project_config(project_dir)

        ttk.Label(self, text='自动按牌号推导庄家方位').grid(
            row=0, column=0, padx=10, pady=10, sticky='e')
        self.declarer_var = tk.BooleanVar(value=cfg.get('auto_declarer_by_board', True))
        ttk.Checkbutton(self, variable=self.declarer_var).grid(row=0, column=1, padx=10, pady=10, sticky='w')

        ttk.Label(self, text='考察首引').grid(
            row=1, column=0, padx=10, pady=5, sticky='e')
        self.lead_var = tk.BooleanVar(value=cfg.get('track_opening_lead', False))
        ttk.Checkbutton(self, variable=self.lead_var).grid(row=1, column=1, padx=(10, 0), pady=5, sticky='w')

        ttk.Label(self, text='首引错误罚分').grid(
            row=2, column=0, padx=10, pady=5, sticky='e')
        self.lead_penalty_var = tk.IntVar(value=cfg.get('lead_penalty_imp', 1))
        penalty_frame = ttk.Frame(self)
        penalty_frame.grid(row=2, column=1, padx=10, pady=5, sticky='w')
        ttk.Entry(penalty_frame, textvariable=self.lead_penalty_var, width=6).pack(side='left')
        ttk.Label(penalty_frame, text='IMP / 次（0 = 不扣分）').pack(side='left', padx=5)

        ttk.Label(self, text='（每场比赛的定约正确加分在成绩汇总 tab 里独立设置）', foreground='gray').grid(
            row=3, column=0, columnspan=2, padx=10, pady=10)

        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=4, column=0, columnspan=2, pady=10)
        ttk.Button(btn_frame, text='保存', command=self._save).pack(side='left', padx=10)
        ttk.Button(btn_frame, text='取消', command=self.destroy).pack(side='left', padx=10)

    def _save(self):
        from . import project as p
        cfg = p.load_project_config(self.project_dir)
        cfg['auto_declarer_by_board'] = self.declarer_var.get()
        cfg['track_opening_lead'] = self.lead_var.get()
        cfg['lead_penalty_imp'] = self.lead_penalty_var.get()
        p.save_project_config(self.project_dir, cfg)
        self.destroy()


class NewMatchDialog(tk.Toplevel):
    def __init__(self, parent, project_dir, on_created=None):
        super().__init__(parent)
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