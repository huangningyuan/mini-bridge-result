import re
from pathlib import Path
from openpyxl import load_workbook, Workbook

from src.project import list_matches, get_score_summary_path
from src.match_editor import load_match_data
from src.formats import apply_summary_format


def _parse_match_num(path):
    m = re.search(r'match(\d+)', Path(path).stem)
    return int(m.group(1)) if m else None


def _pair_key(a, b):
    a = str(a).strip() if a else ''
    b = str(b).strip() if b else ''
    if not a or not b:
        return None
    return tuple(sorted([a, b]))


def _collect_all_match_data(project_dir):
    match_paths = list_matches(project_dir)
    match_nums = sorted(
        n for p in match_paths
        if (n := _parse_match_num(p)) is not None and n != 1
    )
    collected = {}
    for mn in match_nums:
        data = load_match_data(project_dir, mn)
        collected[mn] = data
    return collected


def _sort_data_rows(ws, header_row, data_end_row, sort_col, reverse=True):
    rows = []
    max_col = ws.max_column
    for r in range(header_row + 1, data_end_row + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        raw = ws.cell(r, sort_col).value
        try:
            key = float(raw) if raw is not None else (float('-inf') if reverse else float('inf'))
        except (ValueError, TypeError):
            key = float('-inf') if reverse else float('inf')
        rows.append((key, row_vals))

    rows.sort(key=lambda x: x[0], reverse=reverse)

    for i, (_, row_vals) in enumerate(rows):
        r = header_row + 1 + i
        for c, v in enumerate(row_vals, 1):
            ws.cell(r, c, v)


def sync_score_summary(project_dir):
    summary_path = Path(get_score_summary_path(project_dir))

    if not summary_path.exists():
        wb = Workbook()
        wb.remove(wb.active)
        wb.create_sheet('课堂打牌')
        wb.create_sheet('定约选择')
        wb.create_sheet('首引')
        wb.save(str(summary_path))

    all_data = _collect_all_match_data(project_dir)
    match_nums = sorted(all_data.keys())

    wb = load_workbook(str(summary_path))

    _sync_table_play(wb, all_data, match_nums)
    _sync_contract_rate(wb, all_data, match_nums)
    _sync_lead_errors(wb, all_data, match_nums)

    for name in ['课堂打牌', '定约选择', '首引']:
        ws = wb[name]
        _prune_extra_match_cols(ws, match_nums)
        apply_summary_format(ws, name)

    wb.save(str(summary_path))
    wb.close()
    return len(match_nums)


def _ensure_match_columns(ws, match_nums, header_row=1):
    existing = {}
    for c in range(1, ws.max_column + 1):
        h = ws.cell(header_row, c).value
        if h is not None:
            try:
                existing[int(h)] = c
            except (ValueError, TypeError):
                pass

    for mn in match_nums:
        if mn not in existing:
            new_col = ws.max_column + 1
            ws.cell(header_row, new_col, mn)
            existing[mn] = new_col

    return existing


def _prune_extra_match_cols(ws, match_nums, header_row=1):
    keep = set(match_nums)
    cols_to_delete = []
    for c in range(ws.max_column, 0, -1):
        h = ws.cell(header_row, c).value
        if h is not None:
            try:
                n = int(h)
                if n not in keep:
                    cols_to_delete.append(c)
            except (ValueError, TypeError):
                pass
    for c in sorted(cols_to_delete, reverse=True):
        ws.delete_cols(c)


def _find_student_end_row(ws, name_col=1):
    last = 1
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, name_col).value
        if v is not None and str(v).strip():
            last = r
    return last


def _sync_table_play(wb, all_data, match_nums):
    ws = wb['课堂打牌']
    header_row = 1
    rank_col = 1
    p1_col = 2
    p2_col = 3
    avg_col = 4
    partner_count_header = '搭档次数'

    match_col_map = _ensure_match_columns(ws, match_nums, header_row)

    partner_count_col = None
    for c in range(1, ws.max_column + 1):
        if ws.cell(header_row, c).value == partner_count_header:
            partner_count_col = c
            break
    if partner_count_col is None:
        partner_count_col = ws.max_column + 1
        ws.cell(header_row, partner_count_col, partner_count_header)

    pairs = {}
    user_excluded = set()

    for r in range(2, ws.max_row + 1):
        p1 = ws.cell(r, p1_col).value
        p2 = ws.cell(r, p2_col).value
        if not p1 or not p2:
            continue
        key = _pair_key(p1, p2)
        if key is None:
            continue
        pairs[key] = r
        avg_val = ws.cell(r, avg_col).value
        if avg_val is None or avg_val == '':
            user_excluded.add(key)

    for mn in match_nums:
        data = all_data[mn]
        for t in data['tables']:
            ns_key = _pair_key(t.get('north'), t.get('south'))
            ew_key = _pair_key(t.get('east'), t.get('west'))
            for key in (ns_key, ew_key):
                if key and key not in pairs:
                    new_r = ws.max_row + 1
                    ws.cell(new_r, p1_col, key[0])
                    ws.cell(new_r, p2_col, key[1])
                    pairs[key] = new_r

    pair_vps = {}
    for mn in match_nums:
        data = all_data[mn]
        for t in data['tables']:
            ns_key = _pair_key(t.get('north'), t.get('south'))
            ew_key = _pair_key(t.get('east'), t.get('west'))
            if ns_key:
                pair_vps.setdefault(ns_key, {})[mn] = t['ns_vp']
            if ew_key:
                pair_vps.setdefault(ew_key, {})[mn] = t['ew_vp']

    for key, r in pairs.items():
        vps_map = pair_vps.get(key, {})
        for mn in match_nums:
            col = match_col_map[mn]
            ws.cell(r, col).value = vps_map.get(mn)

        count = len(vps_map)
        ws.cell(r, partner_count_col, count)

        if key in user_excluded:
            ws.cell(r, avg_col).value = None
            ws.cell(r, rank_col).value = None
            continue

        avg_val = round(sum(vps_map.values()) / count, 2) if count > 0 else None
        ws.cell(r, avg_col, avg_val)

        if key in user_excluded:
            ws.cell(r, avg_col).value = None
            ws.cell(r, rank_col).value = None
            continue

    pair_max_row = max(pairs.values()) if pairs else header_row
    _sort_data_rows(ws, header_row, pair_max_row, avg_col, reverse=True)

    rank = 1
    for r in range(header_row + 1, pair_max_row + 1):
        avg_val = ws.cell(r, avg_col).value
        if avg_val is not None:
            ws.cell(r, rank_col, rank)
            rank += 1
        else:
            ws.cell(r, rank_col).value = None


def _sync_contract_rate(wb, all_data, match_nums):
    ws = wb['定约选择']
    name_col = 1
    avg_col = 2
    header_row = 1

    match_col_map = _ensure_match_columns(ws, match_nums, header_row)

    students = {}
    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, name_col).value
        if name and str(name).strip():
            students[str(name).strip()] = r

    for mn in match_nums:
        data = all_data[mn]
        for p in data['personal_stats']:
            name = str(p.get('name', '')).strip()
            if name and name not in students:
                new_r = ws.max_row + 1
                ws.cell(new_r, name_col, name)
                students[name] = new_r

    student_rates = {}
    for mn in match_nums:
        data = all_data[mn]
        for p in data['personal_stats']:
            name = str(p.get('name', '')).strip()
            rate = p.get('correct_rate')
            if name and name in students and rate is not None:
                student_rates.setdefault(name, {})[mn] = rate

    for name, r in students.items():
        rates_map = student_rates.get(name, {})
        for mn in match_nums:
            col = match_col_map[mn]
            ws.cell(r, col).value = rates_map.get(mn)

        vals = list(rates_map.values())
        avg_val = round(sum(vals) / len(vals), 4) if vals else None
        ws.cell(r, avg_col, avg_val)

    student_max_row = _find_student_end_row(ws, name_col)
    _sort_data_rows(ws, header_row, student_max_row, avg_col, reverse=True)

    total_r = student_max_row + 1
    for mn in match_nums:
        col = match_col_map[mn]
        col_vals = []
        for r in students.values():
            v = ws.cell(r, col).value
            if v is not None and v != '':
                try:
                    col_vals.append(float(v))
                except (ValueError, TypeError):
                    pass
        avg_val = round(sum(col_vals) / len(col_vals), 4) if col_vals else None
        ws.cell(total_r, col, avg_val)
    ws.cell(total_r, name_col, '平均')


def _sync_lead_errors(wb, all_data, match_nums):
    ws = wb['首引']
    name_col = 1
    total_col = 2
    header_row = 1

    match_col_map = _ensure_match_columns(ws, match_nums, header_row)

    students = {}
    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, name_col).value
        if name and str(name).strip():
            students[str(name).strip()] = r

    for mn in match_nums:
        data = all_data[mn]
        for p in data['personal_stats']:
            name = str(p.get('name', '')).strip()
            if name and name not in students:
                new_r = ws.max_row + 1
                ws.cell(new_r, name_col, name)
                students[name] = new_r

    student_errors = {}
    for mn in match_nums:
        data = all_data[mn]
        for p in data['personal_stats']:
            name = str(p.get('name', '')).strip()
            err = p.get('lead_errors')
            if name and name in students and err is not None:
                student_errors.setdefault(name, {})[mn] = err

    for name, r in students.items():
        errors_map = student_errors.get(name, {})
        for mn in match_nums:
            col = match_col_map[mn]
            ws.cell(r, col).value = errors_map.get(mn)

        total_val = sum(errors_map.values()) if errors_map else None
        ws.cell(r, total_col, total_val)

    student_max_row = _find_student_end_row(ws, name_col)
    _sort_data_rows(ws, header_row, student_max_row, total_col, reverse=True)

    total_r = student_max_row + 1
    for mn in match_nums:
        col = match_col_map[mn]
        s = 0
        has = False
        for r in range(header_row + 1, student_max_row + 1):
            v = ws.cell(r, col).value
            if v is not None and v != '':
                try:
                    s += int(v)
                    has = True
                except (ValueError, TypeError):
                    pass
        ws.cell(total_r, col).value = s if has else None
    ws.cell(total_r, name_col, '总计')