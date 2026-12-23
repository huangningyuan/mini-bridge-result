import json
import os
import re

import openpyxl

from .formats import strip_excel_tables
from . import students as students_module
from .contract import calc_imp
from .vp import calc_vp

PROJECT_CONFIG_FILENAME = 'project.json'


def _ensure_dir(path):
    if not os.path.exists(path):
        os.makedirs(path)


def _default_score_summary_filename(project_dir):
    folder_name = os.path.basename(os.path.normpath(project_dir))
    return '%s比赛成绩.xlsx' % folder_name


def _infer_prefix_from_existing(scores_dir):
    """扫描成绩目录，推断实际 match 文件的前缀。取出现次数最多的前缀。"""
    entries = _scan_match_files(scores_dir)
    if not entries:
        return 'match'
    from collections import Counter
    counts = Counter(p for p, n, f in entries)
    return counts.most_common(1)[0][0]


def _infer_score_summary_filename(scores_dir):
    """扫描成绩目录里所有非 match 的 .xlsx，尝试打开识别汇总表格式
    （sheet 同时含 '课堂打牌' 和 '定约选择'），找到返回文件名，找不到返回 None。"""
    if not os.path.isdir(scores_dir):
        return None
    match_names = set(f for p, n, f in _scan_match_files(scores_dir))
    for f in os.listdir(scores_dir):
        if not f.lower().endswith('.xlsx'):
            continue
        if f in match_names:
            continue
        fpath = os.path.join(scores_dir, f)
        if not os.path.isfile(fpath):
            continue
        try:
            wb = openpyxl.load_workbook(fpath, read_only=True)
            names = wb.sheetnames
            wb.close()
            if '课堂打牌' in names and '定约选择' in names:
                return f
        except Exception:
            continue
    return None


def init_project(project_dir):
    """Initialize a new project directory structure."""
    _ensure_dir(project_dir)
    _ensure_dir(os.path.join(project_dir, '成绩'))
    _ensure_dir(os.path.join(project_dir, '牌型表'))
    
    config_path = os.path.join(project_dir, PROJECT_CONFIG_FILENAME)
    if not os.path.exists(config_path):
        scores_dir = os.path.join(project_dir, '成绩')
        prefix = _infer_prefix_from_existing(scores_dir)
        inferred_summary = _infer_score_summary_filename(scores_dir)
        config = {
            'auto_declarer_by_board': True,
            'track_opening_lead': False,
            'lead_penalty_imp': 1,
            'last_match_number': 0,
            'score_summary_filename': inferred_summary or _default_score_summary_filename(project_dir),
            'match_file_prefix': prefix,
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
        cfg = json.load(f)
    dirty = False
    scores_dir = os.path.join(project_dir, '成绩')
    if 'match_file_prefix' not in cfg:
        cfg['match_file_prefix'] = _infer_prefix_from_existing(scores_dir)
        dirty = True
    if 'score_summary_filename' not in cfg:
        inferred = _infer_score_summary_filename(scores_dir)
        if inferred:
            cfg['score_summary_filename'] = inferred
        else:
            cfg['score_summary_filename'] = _default_score_summary_filename(project_dir)
        dirty = True
    else:
        cur_path = os.path.join(scores_dir, cfg['score_summary_filename'])
        if not os.path.exists(cur_path):
            inferred = _infer_score_summary_filename(scores_dir)
            if inferred:
                cfg['score_summary_filename'] = inferred
                dirty = True
    if dirty:
        save_project_config(project_dir, cfg)
    return cfg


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
    cfg = load_project_config(project_dir)
    prefix = cfg.get('match_file_prefix', 'match')
    scores_dir = os.path.join(project_dir, '成绩')
    default_name = '%s%d.xlsx' % (prefix, match_number)
    default_path = os.path.join(scores_dir, default_name)
    if os.path.exists(default_path):
        return default_path
    for pfx, num, fname in _scan_match_files(scores_dir):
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
    cfg = load_project_config(project_dir)
    prefix = cfg.get('match_file_prefix', 'match')
    entries = _scan_match_files(scores_dir)
    by_num = {}
    for pfx, num, fname in entries:
        if num not in by_num:
            by_num[num] = (pfx, num, fname)
        elif pfx == prefix:
            by_num[num] = (pfx, num, fname)
    deduped = list(by_num.values())
    deduped.sort(key=lambda x: x[1])
    return [os.path.join(scores_dir, fname) for pfx, num, fname in deduped]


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
    return removed


def create_match_file(project_dir, match_number, total_boards, table_count):
    """Create a blank match xlsx with '成绩' sheet + 1..N board sheets.
    col F (index 6) row 1 is intentionally left blank — it will hold the
    standard result string (dynamic, written later by generate_board_table
    or by user filling in GUI). Table rows are NOT pre-created; they are
    added when the user fills table rosters in the GUI."""
    wb = openpyxl.Workbook()
    ws_main = wb.active
    ws_main.title = '成绩'

    cfg = load_project_config(project_dir)
    track_lead = cfg.get('track_opening_lead', False)

    main_headers = ['桌号', '北', '南', '东', '西', '南北IMP', '东西IMP',
                    '南北调整分', '东西调整分', '南北VP', '东西VP', '完成牌数']
    for col_idx, h in enumerate(main_headers, 1):
        ws_main.cell(row=1, column=col_idx, value=h)

    for t in range(1, total_boards + 1):
        ws = wb.create_sheet(title=str(t))
        board_headers = ['桌号', '分数', '标准分', '分差', 'IMP',
                         '', '首引', '定约正确']
        if track_lead:
            board_headers.append('首引检查')
        for col_idx, h in enumerate(board_headers, 1):
            ws.cell(row=1, column=col_idx, value=h)

    path = get_match_path(project_dir, match_number)
    wb.save(path)
    return path


def generate_board_table(project_dir, match_number, pbn_path):
    """从 PBN 生成牌型表 Excel 到 项目目录/牌型表/{match_number}.xlsx，
    并把庄位占位写入 match xlsx 每副牌 sheet 的 col F row 1（标准结果位置，
    先用庄位字母占位，用户在 GUI 录入完整标准结果后保存时会覆盖）。
    返回生成的 Excel 路径和牌数。"""
    from .pbn_reader import write_board_table_excel, build_board_table_data
    board_dir = os.path.join(project_dir, '牌型表')
    if not os.path.isdir(board_dir):
        os.makedirs(board_dir)
    output_path = os.path.join(board_dir, '%d.xlsx' % match_number)
    rows = write_board_table_excel(pbn_path, output_path)

    match_path = get_match_path(project_dir, match_number)
    if os.path.isfile(match_path):
        declarer_map = {r['board_num']: r['declarer'] for r in rows}
        try:
            import openpyxl
            wb = openpyxl.load_workbook(match_path)
            strip_excel_tables(wb)
            for sn in wb.sheetnames:
                if not sn.isdigit():
                    continue
                board_num = int(sn)
                if board_num not in declarer_map:
                    continue
                ws = wb[sn]
                existing = str(ws.cell(row=1, column=6).value or '').strip()
                if not existing or existing in ('N', 'E', 'S', 'W'):
                    ws.cell(row=1, column=6).value = declarer_map[board_num]
            wb.save(match_path)
        except Exception:
            pass

    return output_path, len(rows)


def update_board_cells(project_dir, match_number, board_num, table_num, **kwargs):
    """Update cells for a specific board and table. kwargs keys map to header names."""
    path = get_match_path(project_dir, match_number)
    wb = openpyxl.load_workbook(path)
    strip_excel_tables(wb)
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
    strip_excel_tables(wb)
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


def get_last_match_table_count(project_dir, exclude_number=None):
    """返回上一场比赛（编号最大且排除当前场）的桌数。找不到任何有桌数据的比赛返回 None。"""
    scores_dir = os.path.join(project_dir, '成绩')
    entries = _scan_match_files(scores_dir)
    if not entries:
        return None
    entries.sort(key=lambda x: x[1], reverse=True)
    for prefix, num, fname in entries:
        if exclude_number is not None and num == exclude_number:
            continue
        from .match_io import load_match_data
        data = load_match_data(project_dir, num)
        if data and data.get('tables'):
            return len(data['tables'])
    return None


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