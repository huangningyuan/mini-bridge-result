import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from openpyxl import load_workbook

from .formats import strip_excel_tables

try:
    from tkinterdnd2 import DND_FILES
    _HAS_DND = True
except ImportError:
    _HAS_DND = False

from .gui_dialogs import StudentManageDialog, SettingsDialog, NewMatchDialog
from .score_summary import (
    parse_homework_file,
    import_homework_to_summary, remove_homework_from_summary,
    clear_match_from_summary
)
from .project import load_project_config, save_project_config


class ProjectWindow(tk.Toplevel):
    def __init__(self, parent, project_dir):
        super().__init__(parent)
        self.transient(parent)
        self.title('项目：%s' % os.path.basename(project_dir))
        self.geometry('1100x700')
        self.project_dir = project_dir
        self._project_cfg = load_project_config(project_dir)

        self._auto_extract_students()

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill='both', expand=True, padx=5, pady=5)

        self._build_match_list_tab()
        self._build_score_summary_tab()

        if _HAS_DND:
            self._init_dnd()

    def _auto_extract_students(self):
        from . import project as p
        students_file = os.path.join(self.project_dir, 'students.json')
        if not os.path.exists(students_file):
            added = p.extract_students_from_matches(self.project_dir)
            if added > 0:
                print('[自动提取] 从旧 match 文件提取了 %d 名学生到 students.json' % added)

    def _build_match_list_tab(self):
        tab = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(tab, text='比赛列表')

        top = ttk.Frame(tab)
        top.pack(fill='x', pady=(0, 5))
        ttk.Button(top, text='学生名单管理', command=self._manage_students).pack(side='left', padx=3)
        ttk.Button(top, text='比赛设置', command=self._match_settings).pack(side='left', padx=3)
        ttk.Button(top, text='新建比赛', command=self._new_match).pack(side='left', padx=3)
        ttk.Button(top, text='打开文件夹', command=self._open_folder).pack(side='left', padx=3)
        ttk.Button(top, text='删除比赛', command=self._delete_match).pack(side='left', padx=3)
        ttk.Button(top, text='清除该场汇总', command=self._clear_match_summary).pack(side='left', padx=3)

        cols = ('number', 'boards', 'tables')
        self.tree = ttk.Treeview(tab, columns=cols, show='headings', height=20)
        self.tree.heading('number', text='场次')
        self.tree.heading('boards', text='牌数')
        self.tree.heading('tables', text='桌数')
        self.tree.column('number', width=80, anchor='center')
        self.tree.column('boards', width=80, anchor='center')
        self.tree.column('tables', width=80, anchor='center')
        self.tree.tag_configure('odd', background='#f5f5f5')
        self.tree.pack(fill='both', expand=True, side='left')
        self.tree.bind('<Double-1>', lambda e: self._open_match())
        self.tree.bind('<Delete>', lambda e: self._delete_match())

        self._refresh_match_list()

    def _build_score_summary_tab(self):
        self.score_tab_frame = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.score_tab_frame, text='成绩汇总')

        toolbar = ttk.Frame(self.score_tab_frame)
        toolbar.pack(fill='x', pady=(0, 5))
        ttk.Button(toolbar, text='导入课后练习', command=self._import_homework).pack(side='left', padx=3)
        ttk.Button(toolbar, text='删除课后练习', command=self._remove_homework).pack(side='left', padx=3)
        if _HAS_DND:
            ttk.Label(toolbar, text='（可拖拽 .xls 到窗口）', foreground='gray').pack(side='left', padx=6)
        self.sync_status = ttk.Label(toolbar, text='', foreground='gray')
        self.sync_status.pack(side='left', padx=10)

        self.score_inner = ttk.Notebook(self.score_tab_frame)
        self.score_inner.pack(fill='both', expand=True)

        self._build_play_tab(self.score_inner)
        self._build_contract_tab(self.score_inner)
        self._build_lead_tab(self.score_inner)
        self._build_homework_points_tab(self.score_inner)
        self._build_homework_done_tab(self.score_inner)

        self._refresh_all_tabs()

    def _build_play_tab(self, parent):
        frame = ttk.Frame(parent)
        parent.add(frame, text='课堂打牌')

        container = ttk.Frame(frame)
        container.pack(fill='both', expand=True)

        vsb = ttk.Scrollbar(container, orient='vertical')
        vsb.pack(side='right', fill='y')

        self.play_tree = ttk.Treeview(container, show='headings', yscrollcommand=vsb.set, height=20)
        vsb.config(command=self.play_tree.yview)
        self.play_tree.pack(fill='both', expand=True)
        self.play_tree.tag_configure('odd', background='#f5f5f5')
        self.play_tree.tag_configure('summary', background='#e8e8e8', font=('等线', 10, 'bold'))
        self.play_tree.bind('<ButtonRelease-1>', self._on_play_tree_click)

        self.play_headers = []

    def _build_contract_tab(self, parent):
        frame = ttk.Frame(parent)
        parent.add(frame, text='定约选择')

        container = ttk.Frame(frame)
        container.pack(fill='both', expand=True)

        vsb = ttk.Scrollbar(container, orient='vertical')
        vsb.pack(side='right', fill='y')

        self.contract_tree = ttk.Treeview(container, show='headings', yscrollcommand=vsb.set, height=20)
        vsb.config(command=self.contract_tree.yview)
        self.contract_tree.pack(fill='both', expand=True)
        self.contract_tree.tag_configure('odd', background='#f5f5f5')
        self.contract_tree.tag_configure('summary', background='#e8e8e8', font=('等线', 10, 'bold'))

    def _build_lead_tab(self, parent):
        frame = ttk.Frame(parent)
        parent.add(frame, text='首引')

        container = ttk.Frame(frame)
        container.pack(fill='both', expand=True)

        vsb = ttk.Scrollbar(container, orient='vertical')
        vsb.pack(side='right', fill='y')

        self.lead_tree = ttk.Treeview(container, show='headings', yscrollcommand=vsb.set, height=20)
        vsb.config(command=self.lead_tree.yview)
        self.lead_tree.pack(fill='both', expand=True)
        self.lead_tree.tag_configure('odd', background='#f5f5f5')
        self.lead_tree.tag_configure('summary', background='#e8e8e8', font=('等线', 10, 'bold'))

    def _build_homework_points_tab(self, parent):
        frame = ttk.Frame(parent)
        parent.add(frame, text='课后练习')

        container = ttk.Frame(frame)
        container.pack(fill='both', expand=True)

        vsb = ttk.Scrollbar(container, orient='vertical')
        vsb.pack(side='right', fill='y')

        self.hw_points_tree = ttk.Treeview(container, show='headings', yscrollcommand=vsb.set, height=20)
        vsb.config(command=self.hw_points_tree.yview)
        self.hw_points_tree.pack(fill='both', expand=True)
        self.hw_points_tree.tag_configure('odd', background='#f5f5f5')

    def _build_homework_done_tab(self, parent):
        frame = ttk.Frame(parent)
        parent.add(frame, text='课后练习完成')

        container = ttk.Frame(frame)
        container.pack(fill='both', expand=True)

        vsb = ttk.Scrollbar(container, orient='vertical')
        vsb.pack(side='right', fill='y')

        self.hw_done_tree = ttk.Treeview(container, show='headings', yscrollcommand=vsb.set, height=20)
        vsb.config(command=self.hw_done_tree.yview)
        self.hw_done_tree.pack(fill='both', expand=True)
        self.hw_done_tree.tag_configure('odd', background='#f5f5f5')
        self.hw_done_tree.tag_configure('summary', background='#e8e8e8', font=('等线', 10, 'bold'))

    def _get_summary_path(self):
        from .project import get_score_summary_path
        return get_score_summary_path(self.project_dir)

    def _refresh_all_tabs(self):
        self._refresh_play_tab()
        self._refresh_contract_tab()
        self._refresh_lead_tab()
        self._refresh_hw_points_tab()
        self._refresh_hw_done_tab()

    def _refresh_play_tab(self):
        for item in self.play_tree.get_children():
            self.play_tree.delete(item)

        self.play_data_rows = []
        path = self._get_summary_path()
        if not os.path.exists(path):
            self.play_tree['columns'] = ()
            self.play_tree.insert('', 'end', values=('（请先创建项目或同步）',))
            return

        wb = load_workbook(path, data_only=True)
        if '课堂打牌' not in wb.sheetnames:
            wb.close()
            self.play_tree['columns'] = ()
            self.play_tree.insert('', 'end', values=('（Excel 中暂无课堂打牌 sheet）',))
            return

        ws = wb['课堂打牌']

        match_cols_info = []
        for c in range(5, ws.max_column + 1):
            h = ws.cell(1, c).value
            if h is not None and str(h).strip().isdigit():
                match_cols_info.append((int(h), c))

        match_cols_info.sort(key=lambda x: x[0])

        rows = []
        for r in range(2, ws.max_row + 1):
            p1 = ws.cell(r, 2).value
            p2 = ws.cell(r, 3).value
            if not p1 or not p2:
                continue
            avg = ws.cell(r, 4).value
            try:
                avg = float(avg) if avg is not None else None
            except (ValueError, TypeError):
                avg = None
            rank = ws.cell(r, 1).value
            vals = {}
            for mn, col in match_cols_info:
                vals[mn] = ws.cell(r, col).value
            rows.append({
                'rank': rank, 'p1': p1, 'p2': p2, 'avg': avg,
                'match_vals': vals, 'row': r
            })

        wb.close()

        col_ids = ['rank', 'p1', 'p2', 'avg'] + ['m%d' % mn for mn, _ in match_cols_info] + ['active']
        self.play_tree['columns'] = col_ids

        self.play_tree.heading('rank', text='排名')
        self.play_tree.heading('p1', text='牌手1')
        self.play_tree.heading('p2', text='牌手2')
        self.play_tree.heading('avg', text='平均VP')
        self.play_tree.column('rank', width=50, anchor='center')
        self.play_tree.column('p1', width=90, anchor='center')
        self.play_tree.column('p2', width=90, anchor='center')
        self.play_tree.column('avg', width=80, anchor='center')

        for mn, col in match_cols_info:
            self.play_tree.heading('m%d' % mn, text=str(mn))
            self.play_tree.column('m%d' % mn, width=55, anchor='center')

        self.play_tree.heading('active', text='活跃')
        self.play_tree.column('active', width=60, anchor='center')

        self.play_data_rows = rows

        for i, row in enumerate(rows):
            active = '是' if row['avg'] is not None else '否'
            values = (
                row['rank'] if row['rank'] is not None else '',
                row['p1'], row['p2'],
                round(row['avg'], 2) if row['avg'] is not None else '',
            )
            for mn, _ in match_cols_info:
                v = row['match_vals'].get(mn)
                values += (v if v is not None else '',)
            values += (active,)
            tag = 'odd' if i % 2 == 1 else 'even'
            self.play_tree.insert('', 'end', iid=str(row['row']), values=values, tags=(tag,))

    def _on_play_tree_click(self, event):
        region = self.play_tree.identify('region', event.x, event.y)
        if region != 'cell':
            return

        item = self.play_tree.identify_row(event.y)
        col = self.play_tree.identify_column(event.x)
        if not item or not col:
            return

        col_idx = int(col.replace('#', '')) - 1
        if col_idx >= len(self.play_tree['columns']):
            return
        col_id = self.play_tree['columns'][col_idx]
        if col_id != 'active':
            return

        row_data = None
        for r in self.play_data_rows:
            if str(r['row']) == item:
                row_data = r
                break
        if row_data is None:
            return

        new_state = '否' if row_data['avg'] is not None else '是'
        if new_state == '是':
            conflict = self._check_active_conflict(row_data)
            if conflict:
                messagebox.showwarning('冲突', f'{conflict}\n\n该牌手已有活跃搭档，请先处理。')
                return

        action = '取消活跃排名' if new_state == '否' else '设为活跃排名'
        if not messagebox.askyesno('确认', f'{row_data["p1"]} + {row_data["p2"]}\n\n{action}？'):
            return

        self._toggle_pair_active(row_data)

    def _check_active_conflict(self, row_data):
        name_partner = {}
        for r in self.play_data_rows:
            if r['row'] == row_data['row']:
                continue
            if r['avg'] is not None:
                name_partner[r['p1']] = f'{r["p1"]}+{r["p2"]}'
                name_partner[r['p2']] = f'{r["p1"]}+{r["p2"]}'
        for name in (row_data['p1'], row_data['p2']):
            if name in name_partner:
                return f'{name} 当前已有活跃搭档：{name_partner[name]}'
        return None

    def _toggle_pair_active(self, row_data):
        path = self._get_summary_path()
        wb = load_workbook(path)
        strip_excel_tables(wb)
        ws = wb['课堂打牌']

        excel_row = row_data['row']

        if row_data['avg'] is None:
            vp_vals = [v for v in row_data['match_vals'].values() if v is not None]
            if not vp_vals:
                messagebox.showwarning('提示', '该搭档对没有任何 VP 数据，无法激活')
                wb.close()
                return
            new_avg = round(sum(vp_vals) / len(vp_vals), 2)
            ws.cell(excel_row, 4).value = new_avg
        else:
            ws.cell(excel_row, 4).value = None

        wb.save(path)
        wb.close()

        self._resort_and_rank_play()
        self._refresh_play_tab()

    def _resort_and_rank_play(self):
        path = self._get_summary_path()
        wb = load_workbook(path)
        strip_excel_tables(wb)
        ws = wb['课堂打牌']

        header_row = 1
        data_rows = []
        last_data_row = 0

        for r in range(2, ws.max_row + 1):
            p1 = ws.cell(r, 2).value
            p2 = ws.cell(r, 3).value
            if not p1 or not p2:
                if last_data_row > 0:
                    break
                continue
            avg_val = ws.cell(r, 4).value
            try:
                key = float(avg_val) if avg_val is not None else float('-inf')
            except (ValueError, TypeError):
                key = float('-inf')
            row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            data_rows.append((key, row_vals))
            last_data_row = r

        if not data_rows:
            wb.close()
            return

        data_rows.sort(key=lambda x: x[0], reverse=True)

        for i, (_, row_vals) in enumerate(data_rows):
            for c, v in enumerate(row_vals, 1):
                ws.cell(header_row + 1 + i, c).value = v

        rank = 1
        for r in range(header_row + 1, header_row + 1 + len(data_rows)):
            avg_val = ws.cell(r, 4).value
            if avg_val is not None:
                ws.cell(r, 1, rank)
                rank += 1
            else:
                ws.cell(r, 1).value = None

        if last_data_row > header_row + len(data_rows):
            for r in range(header_row + 1 + len(data_rows), last_data_row + 1):
                for c in range(1, ws.max_column + 1):
                    ws.cell(r, c).value = None

        wb.save(path)
        wb.close()

    def _refresh_contract_tab(self):
        for item in self.contract_tree.get_children():
            self.contract_tree.delete(item)

        path = self._get_summary_path()
        if not os.path.exists(path):
            self.contract_tree['columns'] = ()
            return

        wb = load_workbook(path, data_only=True)
        if '定约选择' not in wb.sheetnames:
            wb.close()
            return

        ws = wb['定约选择']

        match_cols_info = []
        for c in range(3, ws.max_column + 1):
            h = ws.cell(1, c).value
            if h is not None and str(h).strip().isdigit():
                match_cols_info.append((int(h), c))

        match_cols_info.sort(key=lambda x: x[0])

        col_ids = ['name', 'avg'] + ['m%d' % mn for mn, _ in match_cols_info]
        self.contract_tree['columns'] = col_ids
        self.contract_tree.heading('name', text='姓名')
        self.contract_tree.heading('avg', text='平均')
        self.contract_tree.column('name', width=90, anchor='center')
        self.contract_tree.column('avg', width=70, anchor='center')
        for mn, _ in match_cols_info:
            self.contract_tree.heading('m%d' % mn, text=str(mn))
            self.contract_tree.column('m%d' % mn, width=55, anchor='center')

        rows = []
        summary_row_vals = None
        for r in range(2, ws.max_row + 1):
            name = ws.cell(r, 1).value
            if not name:
                continue
            if isinstance(name, str) and name.strip() in ('平均', '总计'):
                summary_row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
                continue
            avg_val = ws.cell(r, 2).value
            try:
                avg_val = float(avg_val) if avg_val is not None else None
            except (ValueError, TypeError):
                avg_val = None
            try:
                sort_key = avg_val if avg_val is not None else float('-inf')
            except (ValueError, TypeError):
                sort_key = float('-inf')
            row_data = {'sort_key': sort_key, 'name': name, 'avg': avg_val}
            for mn, col in match_cols_info:
                row_data['m%d' % mn] = ws.cell(r, col).value
            rows.append(row_data)

        rows.sort(key=lambda x: x['sort_key'], reverse=True)

        for i, rd in enumerate(rows):
            vals = (rd['name'], round(rd['avg'], 2) if rd['avg'] is not None else '')
            for mn, _ in match_cols_info:
                v = rd.get('m%d' % mn)
                vals += (v if v is not None else '',)
            tag = 'odd' if i % 2 == 1 else 'even'
            self.contract_tree.insert('', 'end', values=vals, tags=(tag,))

        if summary_row_vals:
            vals = (summary_row_vals[0],)
            for v in summary_row_vals[1:]:
                if v is None:
                    vals += ('',)
                elif isinstance(v, float):
                    vals += (round(v, 2),)
                else:
                    vals += (v,)
            self.contract_tree.insert('', 'end', values=vals, tags=('summary',))

        wb.close()

    def _refresh_lead_tab(self):
        for item in self.lead_tree.get_children():
            self.lead_tree.delete(item)

        path = self._get_summary_path()
        if not os.path.exists(path):
            self.lead_tree['columns'] = ()
            return

        wb = load_workbook(path, data_only=True)
        if '首引' not in wb.sheetnames:
            wb.close()
            return

        ws = wb['首引']

        match_cols_info = []
        for c in range(3, ws.max_column + 1):
            h = ws.cell(1, c).value
            if h is not None and str(h).strip().isdigit():
                match_cols_info.append((int(h), c))

        match_cols_info.sort(key=lambda x: x[0])

        col_ids = ['name', 'total'] + ['m%d' % mn for mn, _ in match_cols_info]
        self.lead_tree['columns'] = col_ids
        self.lead_tree.heading('name', text='姓名')
        self.lead_tree.heading('total', text='总次数')
        self.lead_tree.column('name', width=90, anchor='center')
        self.lead_tree.column('total', width=70, anchor='center')
        for mn, _ in match_cols_info:
            self.lead_tree.heading('m%d' % mn, text=str(mn))
            self.lead_tree.column('m%d' % mn, width=55, anchor='center')

        rows = []
        summary_row_vals = None
        for r in range(2, ws.max_row + 1):
            name = ws.cell(r, 1).value
            if not name:
                continue
            if isinstance(name, str) and name.strip() in ('总计', '平均'):
                summary_row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
                continue
            total = ws.cell(r, 2).value
            try:
                sort_key = float(total) if total is not None else float('-inf')
            except (ValueError, TypeError):
                sort_key = float('-inf')
            row_data = {'sort_key': sort_key, 'name': name, 'total': total}
            for mn, col in match_cols_info:
                row_data['m%d' % mn] = ws.cell(r, col).value
            rows.append(row_data)

        rows.sort(key=lambda x: x['sort_key'], reverse=True)

        for i, rd in enumerate(rows):
            vals = (rd['name'], rd['total'] if rd['total'] is not None else '')
            for mn, _ in match_cols_info:
                v = rd.get('m%d' % mn)
                vals += (v if v is not None else '',)
            tag = 'odd' if i % 2 == 1 else 'even'
            self.lead_tree.insert('', 'end', values=vals, tags=(tag,))

        if summary_row_vals:
            vals = (summary_row_vals[0],)
            for v in summary_row_vals[1:]:
                if v is None:
                    vals += ('',)
                elif isinstance(v, float):
                    vals += (round(v, 2),)
                else:
                    vals += (v,)
            self.lead_tree.insert('', 'end', values=vals, tags=('summary',))

        wb.close()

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
                wb = load_workbook(m_path, read_only=True)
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

    def _open_folder(self):
        try:
            os.startfile(self.project_dir)
        except Exception as e:
            messagebox.showerror('失败', str(e))

    def _delete_match(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning('提示', '请先选中要删除的比赛')
            return
        nums = sorted([int(s) for s in sel])
        names = '、'.join(['第%d场' % n for n in nums])
        if not messagebox.askyesno('确认删除',
                                   '确定要删除 %s 的成绩吗？\n删除后成绩文件将被移除，牌型表不受影响。' % names):
            return
        from . import project as p
        removed_total = []
        for n in nums:
            removed = p.delete_match(self.project_dir, n)
            removed_total.extend(removed)
        self._refresh_match_list()
        if removed_total:
            messagebox.showinfo('已删除', '已删除 %s\n共移除 %d 个文件' % (names, len(removed_total)))
        else:
            messagebox.showwarning('提示', '未找到对应文件，可能已被删除')

    def _clear_match_summary(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning('提示', '请先选中要清除的比赛场次')
            return
        nums = sorted([int(s) for s in sel])
        names = '、'.join(['第%d场' % n for n in nums])
        if not messagebox.askyesno('确认清除',
                                   '确定要清除 %s 在成绩汇总表中的数据吗？\n只会清空该场对应的列，不会删除成绩文件。' % names):
            return
        for n in nums:
            clear_match_from_summary(self.project_dir, n)
        self._refresh_all_tabs()
        messagebox.showinfo('已清除', '已清除 %s 在汇总表中的数据' % names)

    def _refresh_hw_points_tab(self):
        for item in self.hw_points_tree.get_children():
            self.hw_points_tree.delete(item)

        path = self._get_summary_path()
        if not os.path.exists(path):
            self.hw_points_tree['columns'] = ()
            return

        wb = load_workbook(path, data_only=False)
        if '课后练习' not in wb.sheetnames:
            wb.close()
            return

        ws = wb['课后练习']

        hw_cols_info = []
        last_col = None
        for c in range(1, ws.max_column + 1):
            h = ws.cell(1, c).value
            if h is None:
                continue
            s = str(h).strip()
            if s == '正分次数':
                last_col = ('正分次数', c)
            elif s.isdigit():
                hw_cols_info.append((int(s), c))

        hw_cols_info.sort(key=lambda x: x[0])

        col_ids = ['name', 'total'] + ['h%d' % n for n, _ in hw_cols_info]
        if last_col:
            col_ids.append('pos_count')
        self.hw_points_tree['columns'] = col_ids
        self.hw_points_tree.heading('name', text='姓名')
        self.hw_points_tree.heading('total', text='总分')
        self.hw_points_tree.column('name', width=90, anchor='center')
        self.hw_points_tree.column('total', width=60, anchor='center')
        for n, _ in hw_cols_info:
            self.hw_points_tree.heading('h%d' % n, text=str(n))
            self.hw_points_tree.column('h%d' % n, width=50, anchor='center')
        if last_col:
            self.hw_points_tree.heading('pos_count', text='正分次数')
            self.hw_points_tree.column('pos_count', width=70, anchor='center')

        rows = []
        for r in range(2, ws.max_row + 1):
            name = ws.cell(r, 1).value
            if not name:
                continue
            total_raw = ws.cell(r, 2).value
            if isinstance(total_raw, str) and total_raw.startswith('='):
                total_val = 0
                for _, col in hw_cols_info:
                    v = ws.cell(r, col).value
                    if v is not None:
                        try:
                            total_val += int(v)
                        except (ValueError, TypeError):
                            pass
                total = total_val
            else:
                total = total_raw
            try:
                sort_key = float(total) if total is not None else float('-inf')
            except (ValueError, TypeError):
                sort_key = float('-inf')
            row_data = {'sort_key': sort_key, 'name': name, 'total': total}
            for n, col in hw_cols_info:
                row_data['h%d' % n] = ws.cell(r, col).value
            if last_col:
                row_data['pos_count'] = ws.cell(r, last_col[1]).value
            rows.append(row_data)

        rows.sort(key=lambda x: x['sort_key'], reverse=True)

        for i, rd in enumerate(rows):
            vals = (rd['name'], rd['total'] if rd['total'] is not None else '')
            for n, _ in hw_cols_info:
                v = rd.get('h%d' % n)
                vals += (v if v is not None else '',)
            if last_col:
                vals += (rd.get('pos_count', ''),)
            tag = 'odd' if i % 2 == 1 else 'even'
            self.hw_points_tree.insert('', 'end', values=vals, tags=(tag,))

        wb.close()

    def _refresh_hw_done_tab(self):
        for item in self.hw_done_tree.get_children():
            self.hw_done_tree.delete(item)

        path = self._get_summary_path()
        if not os.path.exists(path):
            self.hw_done_tree['columns'] = ()
            return

        wb = load_workbook(path, data_only=False)
        if '课后练习完成' not in wb.sheetnames:
            wb.close()
            return

        ws = wb['课后练习完成']

        try:
            total_boards = self._project_cfg.get('hw_total_boards', 8)
        except Exception:
            total_boards = 8

        hw_cols_info = []
        for c in range(3, ws.max_column + 1):
            h = ws.cell(1, c).value
            if h is not None:
                try:
                    hw_cols_info.append((int(h), c))
                except (ValueError, TypeError):
                    pass

        hw_cols_info.sort(key=lambda x: x[0])

        col_ids = ['name', 'total'] + ['h%d' % n for n, _ in hw_cols_info]
        self.hw_done_tree['columns'] = col_ids
        self.hw_done_tree.heading('name', text='姓名')
        self.hw_done_tree.heading('total', text='总分')
        self.hw_done_tree.column('name', width=90, anchor='center')
        self.hw_done_tree.column('total', width=60, anchor='center')
        for n, _ in hw_cols_info:
            self.hw_done_tree.heading('h%d' % n, text=str(n))
            self.hw_done_tree.column('h%d' % n, width=50, anchor='center')

        rows = []
        summary_row_vals = None
        for r in range(2, ws.max_row + 1):
            name = ws.cell(r, 1).value
            if not name:
                continue
            if isinstance(name, str) and name.strip() in ('完成人数',):
                raw_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
                fixed = []
                for v in raw_vals:
                    if isinstance(v, str) and v.startswith('='):
                        pass
                    fixed.append(v)
                summary_row_vals = fixed
                continue
            total_raw = ws.cell(r, 2).value
            if isinstance(total_raw, str) and total_raw.startswith('='):
                total_val = 0
                for _, col in hw_cols_info:
                    v = ws.cell(r, col).value
                    if v is not None:
                        try:
                            if int(v) == total_boards:
                                total_val += 1
                        except (ValueError, TypeError):
                            pass
                total = total_val
            else:
                total = total_raw
            try:
                sort_key = float(total) if total is not None else float('-inf')
            except (ValueError, TypeError):
                sort_key = float('-inf')
            row_data = {'sort_key': sort_key, 'name': name, 'total': total}
            for n, col in hw_cols_info:
                row_data['h%d' % n] = ws.cell(r, col).value
            rows.append(row_data)

        rows.sort(key=lambda x: x['sort_key'], reverse=True)

        for i, rd in enumerate(rows):
            vals = (rd['name'], rd['total'] if rd['total'] is not None else '')
            for n, _ in hw_cols_info:
                v = rd.get('h%d' % n)
                vals += (v if v is not None else '',)
            tag = 'odd' if i % 2 == 1 else 'even'
            self.hw_done_tree.insert('', 'end', values=vals, tags=(tag,))

        if summary_row_vals:
            first = summary_row_vals[0]
            second = summary_row_vals[1] if len(summary_row_vals) > 1 else ''
            if isinstance(second, float):
                second = round(second, 2)
            vals = (first, second)
            for n, col in hw_cols_info:
                v = summary_row_vals[col - 1] if col - 1 < len(summary_row_vals) else None
                if v is None:
                    vals += ('',)
                elif isinstance(v, float):
                    vals += (round(v, 2),)
                else:
                    vals += (v,)
            self.hw_done_tree.insert('', 'end', values=vals, tags=('summary',))

        wb.close()

    def _init_dnd(self):
        try:
            from tkinterdnd2 import DND_FILES
            try:
                self.tk.call('package', 'require', 'tkdnd')
            except Exception:
                pass
            self.drop_target_register(DND_FILES)
            self.dnd_bind('<<Drop>>', self._on_drop)
            for w in (self.notebook, getattr(self, 'score_tab_frame', None), getattr(self, 'score_inner', None)):
                if w is not None:
                    try:
                        w.drop_target_register(DND_FILES)
                        w.dnd_bind('<<Drop>>', self._on_drop)
                    except Exception:
                        pass
        except Exception:
            pass

    def _on_drop(self, event):
        paths = self._parse_dnd_paths(event.data)
        xls_paths = [p for p in paths if p.lower().endswith('.xls')]
        if not xls_paths:
            return
        try:
            tab_idx = self.notebook.index('end') - 1
            self.notebook.select(tab_idx)
        except Exception:
            pass
        self._import_homework_file(xls_paths[0])

    @staticmethod
    def _parse_dnd_paths(data):
        if not data:
            return []
        if data.startswith('{'):
            parts = []
            cur = ''
            in_brace = False
            i = 0
            while i < len(data):
                c = data[i]
                if c == '{':
                    in_brace = True
                elif c == '}':
                    in_brace = False
                    if cur:
                        parts.append(cur)
                        cur = ''
                elif c == ' ' and not in_brace:
                    if cur:
                        parts.append(cur)
                        cur = ''
                else:
                    cur += c
                i += 1
            if cur:
                parts.append(cur)
            return parts
        else:
            return data.split()

    def _import_homework(self):
        from .gui import get_recent_hw_dir, set_recent_hw_dir

        init_dir = get_recent_hw_dir()
        if not init_dir or not os.path.isdir(init_dir):
            init_dir = self.project_dir

        xls_path = filedialog.askopenfilename(
            title='选择课后练习成绩文件（可拖拽 .xls 到窗口）',
            initialdir=init_dir,
            filetypes=[('Excel 文件', '*.xls'), ('所有文件', '*.*')]
        )
        if not xls_path:
            return

        set_recent_hw_dir(os.path.dirname(xls_path))
        self._import_homework_file(xls_path)

    def _get_next_homework_num(self):
        path = self._get_summary_path()
        if not os.path.exists(path):
            return 1
        wb = load_workbook(path, data_only=True)
        max_num = 0
        for sheet_name in ['课后练习完成', '课后练习']:
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            for c in range(3, ws.max_column + 1):
                h = ws.cell(1, c).value
                if h is None:
                    continue
                try:
                    n = int(h)
                except (ValueError, TypeError):
                    continue
                has_data = False
                for r in range(2, ws.max_row + 1):
                    v = ws.cell(r, c).value
                    if v is not None:
                        try:
                            if float(v) > 0:
                                has_data = True
                                break
                        except (ValueError, TypeError):
                            has_data = True
                            break
                if has_data and n > max_num:
                    max_num = n
        wb.close()
        return max_num + 1

    def _import_homework_file(self, xls_path):
        from .gui import set_recent_hw_dir

        if not os.path.isfile(xls_path):
            messagebox.showerror('文件不存在', xls_path)
            return

        if not xls_path.lower().endswith('.xls'):
            messagebox.showerror('格式错误', '请选择 .xls 格式的课后练习文件')
            return

        try:
            mode, students = parse_homework_file(xls_path)
        except Exception as e:
            messagebox.showerror('解析失败', '无法解析该文件:\n%s' % e)
            return

        set_recent_hw_dir(os.path.dirname(xls_path))

        mode_label = '比赛模式（排名积分）' if mode == 'competition' else '完成目标模式（好评数判定）'
        default_boards = self._project_cfg.get('hw_total_boards', 8)
        next_num = self._get_next_homework_num()

        dlg = tk.Toplevel(self)
        dlg.title('导入课后练习')
        dlg.resizable(False, False)
        dlg.transient(self)
        dlg.grab_set()

        def _close_dialog():
            try:
                dlg.grab_release()
            except Exception:
                pass
            dlg.destroy()
            self.lift()
            self.focus_set()

        dlg.protocol('WM_DELETE_WINDOW', _close_dialog)

        ttk.Label(dlg, text='识别到的模式:', font=('', 10)).pack(pady=(18, 2))
        ttk.Label(dlg, text=mode_label, foreground='blue', font=('', 11, 'bold')).pack()

        frame = ttk.Frame(dlg)
        frame.pack(pady=12)

        ttk.Label(frame, text='练习编号:').grid(row=0, column=0, padx=8, pady=5, sticky='e')
        ttk.Label(frame, text=str(next_num), font=('', 11, 'bold'), foreground='blue').grid(row=0, column=1, pady=5)

        ttk.Label(frame, text='总牌数:').grid(row=1, column=0, padx=8, pady=5, sticky='e')
        total_boards_var = tk.StringVar(value=str(default_boards))
        ttk.Entry(frame, textvariable=total_boards_var, width=12).grid(row=1, column=1, pady=5)

        ttk.Label(dlg, text='（总牌数用于判定是否完成全部副数）', foreground='gray').pack(pady=(0, 5))

        btn_frame = ttk.Frame(dlg)
        btn_frame.pack(pady=8)

        def do_import():
            try:
                total_boards = int(total_boards_var.get())
            except ValueError:
                messagebox.showwarning('提示', '请输入有效的总牌数（数字）')
                return

            self._project_cfg['hw_total_boards'] = total_boards
            save_project_config(self.project_dir, self._project_cfg)

            try:
                mode2, count = import_homework_to_summary(
                    self.project_dir, xls_path, next_num, total_boards
                )
                self._refresh_all_tabs()
                _close_dialog()
                import datetime
                now = datetime.datetime.now().strftime('%H:%M:%S')
                self.sync_status.config(
                    text='课后练习已导入 (练习%d, %d人) %s' % (next_num, count, now),
                    foreground='green'
                )
                messagebox.showinfo(
                    '成功', '导入完成！\n\n练习编号: %d\n学生数: %d' % (next_num, count)
                )
            except FileNotFoundError as e:
                messagebox.showerror('失败', str(e))
            except Exception as e:
                messagebox.showerror('失败', str(e))

        ttk.Button(btn_frame, text='取消', command=_close_dialog).pack(side='right', padx=6)
        ttk.Button(btn_frame, text='确定导入', command=do_import).pack(side='right', padx=6)

        dlg.update_idletasks()
        dlg.geometry('420x%d' % (dlg.winfo_reqheight() + 30))

    def _remove_homework(self):
        path = self._get_summary_path()
        if not os.path.exists(path):
            messagebox.showwarning('提示', '汇总表不存在')
            return

        wb = load_workbook(path, data_only=True)
        existing = []
        for sheet_name in ['课后练习完成', '课后练习']:
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            for c in range(3, ws.max_column + 1):
                h = ws.cell(1, c).value
                if h is None:
                    continue
                try:
                    col_num = int(h)
                except (ValueError, TypeError):
                    continue
                if col_num in existing:
                    continue
                has_data = False
                for r in range(2, ws.max_row + 1):
                    v = ws.cell(r, c).value
                    if v is not None:
                        try:
                            if float(v) > 0:
                                has_data = True
                                break
                        except (ValueError, TypeError):
                            has_data = True
                            break
                if has_data:
                    existing.append(col_num)
        wb.close()

        if not existing:
            messagebox.showinfo('提示', '汇总表中暂无课后练习数据')
            return

        dlg = tk.Toplevel(self)
        dlg.title('删除课后练习')
        dlg.resizable(False, False)
        dlg.transient(self)
        dlg.grab_set()

        def _close_dialog():
            try:
                dlg.grab_release()
            except Exception:
                pass
            dlg.destroy()
            self.lift()
            self.focus_set()

        dlg.protocol('WM_DELETE_WINDOW', _close_dialog)

        ttk.Label(dlg, text='当前已有的练习编号:', font=('', 10)).pack(pady=(18, 5))
        ttk.Label(dlg, text=str(sorted(existing)), foreground='blue').pack()

        ttk.Label(dlg, text='要删除的练习编号:').pack(pady=(12, 2))
        hw_num_var = tk.StringVar(value='')
        ttk.Entry(dlg, textvariable=hw_num_var, width=15).pack()

        btn_frame = ttk.Frame(dlg)
        btn_frame.pack(pady=15)

        def do_remove():
            try:
                hw_num = int(hw_num_var.get())
            except ValueError:
                messagebox.showwarning('提示', '请输入有效的练习编号（数字）')
                return
            if hw_num not in existing:
                messagebox.showwarning('提示', f'练习 {hw_num} 不在汇总表中')
                return

            confirm = messagebox.askyesno(
                '确认删除',
                f'确定要删除练习 {hw_num} 的所有数据吗？\n此操作会清空该练习列并重算汇总。',
                parent=dlg
            )
            if not confirm:
                return

            try:
                remove_homework_from_summary(self.project_dir, hw_num)
                self._refresh_all_tabs()
                _close_dialog()
                import datetime
                now = datetime.datetime.now().strftime('%H:%M:%S')
                self.sync_status.config(
                    text=f'练习{hw_num}已删除 {now}',
                    foreground='green'
                )
            except Exception as e:
                messagebox.showerror('失败', str(e))

        ttk.Button(btn_frame, text='取消', command=_close_dialog).pack(side='right', padx=6)
        ttk.Button(btn_frame, text='删除', command=do_remove).pack(side='right', padx=6)

        dlg.update_idletasks()
        dlg.geometry('400x%d' % (dlg.winfo_reqheight() + 30))