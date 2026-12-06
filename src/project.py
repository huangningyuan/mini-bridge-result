import json
import os
import re

import openpyxl

from . import students as students_module
from .contract import calc_imp
from .rotation import declarer_of
from .vp import calc_vp

PROJECT_CONFIG_FILENAME = 'project.json'


def _ensure_dir(path):
    if not os.path.exists(path):
        os.makedirs(path)


def _default_score_summary_filename(project_dir):
    folder_name = os.path.basename(os.path.normpath(project_dir))
    return '%s比赛成绩.xlsx' % folder_name


def init_project(project_dir):
    """Initialize a new project directory structure."""
    _ensure_dir(project_dir)
    _ensure_dir(os.path.join(project_dir, '成绩'))
    _ensure_dir(os.path.join(project_dir, '牌型表'))
    
    config_path = os.path.join(project_dir, PROJECT_CONFIG_FILENAME)
    if not os.path.exists(config_path):
        config = {
            'auto_declarer_by_board': True,
            'track_opening_lead': False,
            'lead_penalty_imp': 1,
            'last_match_number': 0,
            'score_summary_filename': _default_score_summary_filename(project_dir),
            'hw_total_boards': 8,
            'nt_option_3': '02',
            'nt_option_5': '5a',
            'trump_option_4': '02',
            'trump_option_5': '5a',
        }
        with open(config_path, 'w', encoding='utf-8') as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
    
    return config


def load_project_config(project_dir):
    path = os.path.join(project_dir, PROJECT_CONFIG_FILENAME)
    if not os.path.exists(path):
        return init_project(project_dir)
    with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)


def save_project_config(project_dir, config):
    path = os.path.join(project_dir, PROJECT_CONFIG_FILENAME)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(config, f, ensure_ascii=False, indent=2)


def _match_file_re():
    return re.compile(r'^(.*?)(\d+)\.xlsx$')


def _scan_match_files(scores_dir):
    """Return list of (prefix, number, filename) tuples for all match-like xlsx files."""
    if not os.path.exists(scores_dir):
        return []
    results = []
    rx = _match_file_re()
    for f in os.listdir(scores_dir):
        m = rx.match(f)
        if m:
            results.append((m.group(1), int(m.group(2)), f))
    return results


def get_match_path(project_dir, match_number):
    scores_dir = os.path.join(project_dir, '成绩')
    default_name = 'match%d.xlsx' % match_number
    default_path = os.path.join(scores_dir, default_name)
    if os.path.exists(default_path):
        return default_path
    for prefix, num, fname in _scan_match_files(scores_dir):
        if num == match_number:
            return os.path.join(scores_dir, fname)
    return default_path


def get_score_summary_path(project_dir):
    cfg = load_project_config(project_dir)
    filename = cfg.get('score_summary_filename', _default_score_summary_filename(project_dir))
    return os.path.join(project_dir, '成绩', filename)


def get_next_match_number(project_dir):
    scores_dir = os.path.join(project_dir, '成绩')
    max_num = 0
    for prefix, num, fname in _scan_match_files(scores_dir):
        if num > max_num:
            max_num = num
    return max_num + 1


def list_matches(project_dir):
    scores_dir = os.path.join(project_dir, '成绩')
    entries = _scan_match_files(scores_dir)
    entries.sort(key=lambda x: x[1])
    return [os.path.join(scores_dir, fname) for prefix, num, fname in entries if prefix]


def match_number_from_filename(filename):
    m = _match_file_re().match(filename)
    if m:
        return int(m.group(2))
    return None


def delete_match(project_dir, match_number):
    removed = []
    xlsx = get_match_path(project_dir, match_number)
    if os.path.exists(xlsx):
        os.remove(xlsx)
        removed.append(xlsx)
    pbn_dir = os.path.join(project_dir, '牌型表')
    if os.path.isdir(pbn_dir):
        candidates = [os.path.join(pbn_dir, f) for f in os.listdir(pbn_dir)
                      if re.match(r'^%d\.pbn$' % match_number, f, re.IGNORECASE)]
        for p in candidates:
            os.remove(p)
            removed.append(p)
    return removed


def create_match_file(project_dir, match_number, total_boards, table_count):
    """Create a blank match xlsx with '成绩' sheet + 1..N board sheets."""
    wb = openpyxl.Workbook()
    ws_main = wb.active
    ws_main.title = '成绩'
    
    main_headers = ['桌号', '北', '南', '东', '西', '南北IMP', '东西IMP',
                    '南北调整分', '东西调整分', '南北VP', '东西VP', '完成牌数']
    for col_idx, h in enumerate(main_headers, 1):
        ws_main.cell(row=1, column=col_idx, value=h)
    
    for t in range(1, table_count + 1):
        r = t + 1
        ws_main.cell(row=r, column=1, value=t)
    
    for b in range(1, total_boards + 1):
        ws = wb.create_sheet(title=str(b))
        board_headers = ['桌号', '分数', '标准分', '分差', 'IMP', '庄家', '定约', '结果',
                         '首引牌张', '首攻是否错误', '备注']
        for col_idx, h in enumerate(board_headers, 1):
            ws.cell(row=1, column=col_idx, value=h)
        for t in range(1, table_count + 1):
            ws.cell(row=t + 1, column=1, value=t)
            ws.cell(row=t + 1, column=6, value=declarer_of(b))
    
    path = get_match_path(project_dir, match_number)
    wb.save(path)
    return path


def update_board_cells(project_dir, match_number, board_num, table_num, **kwargs):
    """Update cells for a specific board and table. kwargs keys map to header names."""
    path = get_match_path(project_dir, match_number)
    wb = openpyxl.load_workbook(path)
    ws = wb[str(board_num)]
    
    col_map = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if isinstance(v, str):
            col_map[v] = c
    
    row = table_num + 1
    for header, value in kwargs.items():
        if header in col_map:
            ws.cell(row=row, column=col_map[header], value=value)
    
    if '分数' in kwargs and '标准分' in kwargs:
        score = kwargs['分数']
        std = kwargs['标准分']
        if score is not None and std is not None and isinstance(score, (int, float)) and isinstance(std, (int, float)):
            ws.cell(row=row, column=col_map['分差'], value=score - std)
            ws.cell(row=row, column=col_map['IMP'], value=calc_imp(score - std))
    
    wb.save(path)


def update_main_sheet(project_dir, match_number):
    """Recompute the main sheet: IMP sums, VP, completed boards, personal stats."""
    path = get_match_path(project_dir, match_number)
    wb = openpyxl.load_workbook(path)
    ws_main = wb['成绩']
    
    table_count = ws_main.max_row - 1
    board_count = 0
    for sheet_name in wb.sheetnames:
        if sheet_name.isdigit():
            board_count = max(board_count, int(sheet_name))
    
    imp_by_table = {}
    n_imp_by_table = {}
    completed_by_table = {}
    
    for b in range(1, board_count + 1):
        ws = wb[str(b)]
        for row in range(2, ws.max_row + 1):
            t = ws.cell(row=row, column=1).value
            imp_val = ws.cell(row=row, column=5).value
            if t is None:
                continue
            t = int(t)
            if imp_val is not None and isinstance(imp_val, (int, float)):
                n_imp_by_table.setdefault(t, 0)
                n_imp_by_table[t] += imp_val
            score_val = ws.cell(row=row, column=2).value
            if score_val is not None:
                completed_by_table[t] = completed_by_table.get(t, 0) + 1
    
    for t in range(1, table_count + 1):
        r = t + 1
        n_imp = n_imp_by_table.get(t, 0)
        ws_main.cell(row=r, column=6, value=n_imp)
        ws_main.cell(row=r, column=7, value=-n_imp)
        
        ns_adj = ws_main.cell(row=r, column=8).value or 0
        ew_adj = ws_main.cell(row=r, column=9).value or 0
        ns_net = n_imp + ns_adj
        ew_net = -n_imp + ew_adj
        
        completed = completed_by_table.get(t, 0)
        ws_main.cell(row=r, column=12, value=completed)
        
        vp_ns, vp_ew = calc_vp(ns_net - ew_net, completed if completed > 0 else 1)
        ws_main.cell(row=r, column=10, value=vp_ns)
        ws_main.cell(row=r, column=11, value=vp_ew)
    
    wb.save(path)


def extract_students_from_matches(project_dir):
    matches = list_matches(project_dir)
    found = {}
    for m_path in matches:
        try:
            wb = openpyxl.load_workbook(m_path, read_only=True)
            if '成绩' not in wb.sheetnames:
                wb.close()
                continue
            ws = wb['成绩']
            for r in range(1, ws.max_row + 1):
                cls = ws.cell(r, 18).value
                name = ws.cell(r, 19).value
                if cls and name and isinstance(name, str) and isinstance(cls, str):
                    name = name.strip()
                    cls = cls.strip()
                    if name in ('姓名', '') or cls in ('班级', ''):
                        continue
                    if name not in found:
                        found[name] = cls
            wb.close()
        except Exception:
            continue
    if found:
        existing = students_module.load_students(project_dir)
        existing_names = {s['name'] for s in existing}
        added = 0
        for name, cls in found.items():
            if name not in existing_names:
                existing.append({'name': name, 'class': cls, 'active': True})
                added += 1
        students_module.save_students(project_dir, existing)
        return added
    return 0


def extract_match_bonus(match_path):
    """从 match Excel 的成绩 sheet 全 sheet 搜索 '定约正确加分: N'，找不到返回 None。
    同时兼容旧位置（判罚说明区顶部）和新位置（sheet 底部）。"""
    if not os.path.exists(match_path):
        return None
    try:
        wb = openpyxl.load_workbook(match_path, read_only=True, data_only=True)
        if '成绩' not in wb.sheetnames:
            wb.close()
            return None
        ws = wb['成绩']
        for r in range(1, ws.max_row + 1):
            v = ws.cell(r, 1).value
            if isinstance(v, str) and v.strip():
                m = re.match(r'^定约正确加分\s*[:：]\s*(-?\d+)', v.strip())
                if m:
                    wb.close()
                    return int(m.group(1))
        wb.close()
    except Exception:
        pass
    return None


def get_last_match_bonus(project_dir):
    """返回上一场比赛（match 编号最大）的 bonus。找不到任何 match 或 match 没写 bonus，返回硬编码默认值 3。"""
    scores_dir = os.path.join(project_dir, '成绩')
    entries = _scan_match_files(scores_dir)
    if not entries:
        return 3
    entries.sort(key=lambda x: x[1], reverse=True)
    for prefix, num, fname in entries:
        path = os.path.join(scores_dir, fname)
        b = extract_match_bonus(path)
        if b is not None:
            return b
    return 3


def save_match_bonus_to_sheet(wb, bonus_value):
    """向已加载的 match workbook 的成绩 sheet 底部写入 '定约正确加分: N'。
    会先彻底删除所有旧 bonus 行（从后往前 delete_rows 避免行号错位），确保最终只有底部一个。"""
    ws = wb['成绩']
    old_rows = []
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and re.match(r'^定约正确加分\s*[:：]', v.strip()):
            old_rows.append(r)
    for r in reversed(old_rows):
        ws.delete_rows(r)
    ws.cell(ws.max_row + 1, 1, '定约正确加分: %d' % bonus_value)