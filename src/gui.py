import os
import json
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

GLOBAL_CONFIG_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'data')
GLOBAL_CONFIG_FILE = os.path.join(GLOBAL_CONFIG_DIR, 'global_config.json')

def load_global_config():
    if not os.path.exists(GLOBAL_CONFIG_DIR):
        os.makedirs(GLOBAL_CONFIG_DIR)
    if not os.path.exists(GLOBAL_CONFIG_FILE):
        return {'recent_projects': []}
    with open(GLOBAL_CONFIG_FILE, 'r', encoding='utf-8') as f:
        return json.load(f)

def save_global_config(cfg):
    if not os.path.exists(GLOBAL_CONFIG_DIR):
        os.makedirs(GLOBAL_CONFIG_DIR)
    with open(GLOBAL_CONFIG_FILE, 'w', encoding='utf-8') as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

def add_recent_project(path):
    cfg = load_global_config()
    recents = [p for p in cfg.get('recent_projects', []) if p != path]
    recents.insert(0, path)
    cfg['recent_projects'] = recents[:10]
    save_global_config(cfg)


class MainWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('迷你桥牌课堂成绩管理')
        self.geometry('900x650')
        self.current_project = None
        self._build_ui()
        self._refresh_recent()

    def _build_ui(self):
        top = ttk.Frame(self, padding=10)
        top.pack(fill='x')
        ttk.Button(top, text='新建项目', command=self._new_project).pack(side='left', padx=5)
        ttk.Button(top, text='打开项目', command=self._open_project).pack(side='left', padx=5)

        self.recent_frame = ttk.LabelFrame(self, text='最近项目', padding=10)
        self.recent_frame.pack(fill='both', expand=True, padx=10, pady=5)

        cols = ('path', 'status')
        self.recent_tree = ttk.Treeview(self.recent_frame, columns=cols, show='headings', height=15)
        self.recent_tree.heading('path', text='路径')
        self.recent_tree.heading('status', text='状态')
        self.recent_tree.column('path', width=600)
        self.recent_tree.column('status', width=80, anchor='center')
        self.recent_tree.tag_configure('odd', background='#f5f5f5')
        self.recent_tree.pack(fill='both', expand=True, side='left')
        self.recent_tree.bind('<Double-1>', lambda e: self._open_selected_recent())

        right = ttk.Frame(self.recent_frame)
        right.pack(fill='y', side='left', padx=(10, 0))
        ttk.Button(right, text='打开', command=self._open_selected_recent).pack(fill='x', pady=2)
        ttk.Button(right, text='删除记录', command=self._remove_recent).pack(fill='x', pady=2)

    def _refresh_recent(self):
        for item in self.recent_tree.get_children():
            self.recent_tree.delete(item)
        cfg = load_global_config()
        recents = cfg.get('recent_projects', [])
        for i, path in enumerate(recents):
            valid = os.path.isdir(path)
            status = '有效' if valid else '已失效'
            tag = 'odd' if i % 2 == 1 else 'even'
            self.recent_tree.insert('', 'end', iid=path, values=(path, status), tags=(tag,))

    def _open_selected_recent(self):
        sel = self.recent_tree.selection()
        if not sel:
            return
        path = sel[0]
        if os.path.isdir(path):
            self._open_project_dir(path)
        else:
            messagebox.showwarning('提示', '该目录已不存在\n请删除此记录')

    def _remove_recent(self):
        sel = self.recent_tree.selection()
        if not sel:
            messagebox.showwarning('提示', '请先选中要删除的记录')
            return
        cfg = load_global_config()
        cfg['recent_projects'] = [p for p in cfg.get('recent_projects', []) if p not in sel]
        save_global_config(cfg)
        self._refresh_recent()

    def _new_project(self):
        dlg = NewProjectDialog(self)
        self.wait_window(dlg)
        if dlg.result_dir:
            self._open_project_dir(dlg.result_dir)

    def _open_project(self):
        path = filedialog.askdirectory(title='选择项目目录')
        if path:
            self._open_project_dir(path)

    def _open_project_dir(self, path):
        add_recent_project(path)
        self._refresh_recent()
        self.current_project = path
        ProjectWindow(self, path)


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


class ProjectWindow(tk.Toplevel):
    def __init__(self, parent, project_dir):
        super().__init__(parent)
        self.title('项目：%s' % os.path.basename(project_dir))
        self.geometry('900x600')
        self.project_dir = project_dir

        self._auto_extract_students()

        top = ttk.Frame(self, padding=10)
        top.pack(fill='x')
        ttk.Button(top, text='学生名单管理', command=self._manage_students).pack(side='left', padx=5)
        ttk.Button(top, text='比赛设置', command=self._match_settings).pack(side='left', padx=5)
        ttk.Button(top, text='新建比赛', command=self._new_match).pack(side='left', padx=5)

        list_frame = ttk.LabelFrame(self, text='比赛列表', padding=10)
        list_frame.pack(fill='both', expand=True, padx=10, pady=5)

        cols = ('number', 'boards', 'tables')
        self.tree = ttk.Treeview(list_frame, columns=cols, show='headings', height=15)
        self.tree.heading('number', text='场次')
        self.tree.heading('boards', text='牌数')
        self.tree.heading('tables', text='桌数')
        self.tree.column('number', width=80, anchor='center')
        self.tree.column('boards', width=80, anchor='center')
        self.tree.column('tables', width=80, anchor='center')
        self.tree.tag_configure('odd', background='#f5f5f5')
        self.tree.pack(fill='both', expand=True, side='left')

        self.tree.bind('<Double-1>', lambda e: self._open_match())

        self._refresh_match_list()

    def _auto_extract_students(self):
        from . import project as p
        students_file = os.path.join(self.project_dir, 'students.json')
        if not os.path.exists(students_file):
            added = p.extract_students_from_matches(self.project_dir)
            if added > 0:
                print('[自动提取] 从旧 match 文件提取了 %d 名学生到 students.json' % added)

    def _refresh_match_list(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        from . import project as p
        matches = p.list_matches(self.project_dir)
        for i, m_path in enumerate(matches):
            number = p.match_number_from_filename(os.path.basename(m_path)) or 0
            boards = 0
            tables = 0
            try:
                import openpyxl
                wb = openpyxl.load_workbook(m_path, read_only=True)
                for sn in wb.sheetnames:
                    if sn.isdigit():
                        boards = max(boards, int(sn))
                if '成绩' in wb.sheetnames:
                    ws = wb['成绩']
                    header_row = None
                    for r in range(1, min(ws.max_row + 1, 10)):
                        if str(ws.cell(r, 1).value).strip() == '桌号':
                            header_row = r
                            break
                    if header_row:
                        for r in range(header_row + 1, ws.max_row + 1):
                            v = ws.cell(r, 1).value
                            if isinstance(v, int):
                                tables += 1
                            else:
                                break
                wb.close()
            except Exception:
                pass
            tag = 'odd' if i % 2 == 1 else 'even'
            self.tree.insert('', 'end', iid=str(number),
                             values=(number, boards, tables), tags=(tag,))

    def _manage_students(self):
        StudentManageDialog(self, self.project_dir)

    def _match_settings(self):
        SettingsDialog(self, self.project_dir)

    def _new_match(self):
        NewMatchDialog(self, self.project_dir, on_created=self._refresh_match_list)

    def _open_match(self):
        sel = self.tree.selection()
        if not sel:
            return
        match_number = int(sel[0])
        from .match_editor import MatchEditorWindow
        MatchEditorWindow(self, self.project_dir, match_number)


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

        ttk.Label(self, text='自动按牌号推导庄家方位（关闭后可手动指定）').grid(
            row=0, column=0, padx=10, pady=10, sticky='e')
        self.declarer_var = tk.BooleanVar(value=cfg.get('auto_declarer_by_board', True))
        ttk.Checkbutton(self, variable=self.declarer_var).grid(row=0, column=1, padx=10, pady=10, sticky='w')

        ttk.Label(self, text='考察首引（开启后需录入首攻是否错误）').grid(
            row=1, column=0, padx=10, pady=5, sticky='e')
        self.lead_var = tk.BooleanVar(value=cfg.get('track_opening_lead', False))
        ttk.Checkbutton(self, variable=self.lead_var).grid(row=1, column=1, padx=10, pady=5, sticky='w')

        ttk.Label(self, text='（每场比赛的定约正确加分在成绩汇总 tab 里独立设置）', foreground='gray').grid(
            row=2, column=0, columnspan=2, padx=10, pady=10)

        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=3, column=0, columnspan=2, pady=10)
        ttk.Button(btn_frame, text='保存', command=self._save).pack(side='left', padx=10)
        ttk.Button(btn_frame, text='取消', command=self.destroy).pack(side='left', padx=10)

    def _save(self):
        from . import project as p
        cfg = p.load_project_config(self.project_dir)
        cfg['auto_declarer_by_board'] = self.declarer_var.get()
        cfg['track_opening_lead'] = self.lead_var.get()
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


def run():
    app = MainWindow()
    app.mainloop()