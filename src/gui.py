import json
import os
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from tkinterdnd2 import DND_FILES
    _HAS_DND = True
except ImportError:
    _HAS_DND = False

def _get_app_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

GLOBAL_CONFIG_DIR = os.path.join(_get_app_dir(), 'data')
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

def get_recent_hw_dir():
    cfg = load_global_config()
    return cfg.get('recent_hw_dir', '')

def set_recent_hw_dir(d):
    cfg = load_global_config()
    cfg['recent_hw_dir'] = d
    save_global_config(cfg)

from .gui_dialogs import NewProjectDialog
from .gui_project import ProjectWindow
class MainWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('迷你桥牌课堂成绩管理')
        self.geometry('900x650')
        self.current_project = None
        if _HAS_DND:
            self._init_dnd()
        self._build_ui()
        self._refresh_recent()

    def _init_dnd(self):
        try:
            from tkinterdnd2 import DND_FILES
            self.tk.call('package', 'require', 'tkdnd')
            self.drop_target_register(DND_FILES)
        except Exception:
            pass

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


def run():
    app = MainWindow()
    app.mainloop()