import re
from pathlib import Path

from openpyxl import load_workbook, Workbook

from .formats import apply_summary_format, is_valid_three_table, strip_excel_tables
from .match_io import load_match_data
from .project import list_matches, get_score_summary_path, match_number_from_filename


def _parse_match_num(path):
    return match_number_from_filename(Path(path).name)


def _pair_key(a, b):
    a = str(a).strip() if a else ''
    b = str(b).strip() if b else ''
    if not a or not b:
        return None
    return tuple(sorted([a, b]))


def _collect_all_match_data(project_dir, only_nums=None):
    match_paths = list_matches(project_dir)
    match_nums = sorted(
        n for p in match_paths
        if (n := _parse_match_num(p)) is not None
    )
    if only_nums is not None:
        match_nums = [n for n in match_nums if n in set(only_nums)]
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
            ws.cell(r, c).value = v


def clear_match_from_summary(project_dir, match_num):
    summary_path = Path(get_score_summary_path(project_dir))
    if not summary_path.exists():
        return False

    wb = load_workbook(str(summary_path))
    strip_excel_tables(wb)

    cleared = False
    for sheet_name in ('课堂打牌', '定约选择', '首引'):
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        col = None
        for c in range(1, ws.max_column + 1):
            h = ws.cell(1, c).value
            if h is not None:
                try:
                    if int(h) == match_num:
                        col = c
                        break
                except (ValueError, TypeError):
                    continue
        if col is None:
            continue
        ws.delete_cols(col, 1)
        cleared = True

    if cleared:
        _recompute_table_play_after_clear(wb, match_num)
        _recompute_contract_rate_after_clear(wb, match_num)
        _recompute_lead_errors_after_clear(wb, match_num, project_dir)
        for name in ('课堂打牌', '定约选择', '首引'):
            if name in wb.sheetnames:
                apply_summary_format(wb[name], name)
        wb.save(str(summary_path))

    wb.close()
    return cleared


def _recompute_table_play_after_clear(wb, cleared_num):
    if '课堂打牌' not in wb.sheetnames:
        return
    ws = wb['课堂打牌']
    header_row = 1
    rank_col = 1
    p1_col = 2
    p2_col = 3
    avg_col = 4
    partner_count_header = '搭档次数'

    partner_count_col = None
    match_cols = []
    for c in range(1, ws.max_column + 1):
        h = ws.cell(header_row, c).value
        if h is not None:
            if h == partner_count_header:
                partner_count_col = c
            else:
                try:
                    n = int(h)
                    if n != cleared_num:
                        match_cols.append((n, c))
                except (ValueError, TypeError):
                    pass
    match_cols.sort(key=lambda x: x[0])

    last_data_row = 1
    for r in range(2, ws.max_row + 1):
        p1 = ws.cell(r, p1_col).value
        p2 = ws.cell(r, p2_col).value
        if p1 and p2:
            last_data_row = r

    for r in range(2, last_data_row + 1):
        count = 0
        sum_v = 0.0
        for _, col in match_cols:
            v = ws.cell(r, col).value
            if v is not None:
                try:
                    fv = float(v)
                    count += 1
                    sum_v += fv
                except (ValueError, TypeError):
                    pass
        if partner_count_col:
            ws.cell(r, partner_count_col, count)

        avg_val = round(sum_v / count, 2) if count > 0 else None
        ws.cell(r, avg_col, avg_val)

    _sort_data_rows(ws, header_row, last_data_row, avg_col, reverse=True)
    rank = 1
    for r in range(header_row + 1, last_data_row + 1):
        avg_val = ws.cell(r, avg_col).value
        if avg_val is not None:
            ws.cell(r, rank_col, rank)
            rank += 1
        else:
            ws.cell(r, rank_col).value = None


def _recompute_contract_rate_after_clear(wb, cleared_num):
    if '定约选择' not in wb.sheetnames:
        return
    ws = wb['定约选择']
    name_col = 1
    avg_col = 2
    header_row = 1

    match_cols = []
    for c in range(1, ws.max_column + 1):
        h = ws.cell(header_row, c).value
        if h is not None:
            try:
                n = int(h)
                if n != cleared_num:
                    match_cols.append((n, c))
            except (ValueError, TypeError):
                pass
    match_cols.sort(key=lambda x: x[0])

    _remove_reserved_rows(ws, name_col)
    student_end = _find_student_end_row(ws, name_col)

    for r in range(2, student_end + 1):
        vals = []
        for _, col in match_cols:
            v = ws.cell(r, col).value
            if v is not None:
                try:
                    vals.append(float(v))
                except (ValueError, TypeError):
                    pass
        avg_val = round(sum(vals) / len(vals), 2) if vals else None
        ws.cell(r, avg_col).value = avg_val

    _sort_data_rows(ws, header_row, student_end, avg_col, reverse=True)

    total_r = student_end + 1
    for _, col in match_cols:
        col_vals = []
        for r in range(2, student_end + 1):
            v = ws.cell(r, col).value
            if v is not None and v != '':
                try:
                    col_vals.append(float(v))
                except (ValueError, TypeError):
                    pass
        avg_val = round(sum(col_vals) / len(col_vals), 2) if col_vals else None
        ws.cell(total_r, col).value = avg_val
    ws.cell(total_r, name_col, '平均')


def _recompute_lead_errors_after_clear(wb, cleared_num, project_dir=None):
    if '首引' not in wb.sheetnames:
        return
    ws = wb['首引']
    name_col = 1
    total_col = 2
    header_row = 1

    all_data = {}
    if project_dir is not None:
        try:
            all_data = _collect_all_match_data(project_dir)
        except Exception:
            all_data = {}

    match_cols = []
    for c in range(1, ws.max_column + 1):
        h = ws.cell(header_row, c).value
        if h is not None:
            try:
                n = int(h)
                match_cols.append((n, c))
            except (ValueError, TypeError):
                pass
    match_cols.sort(key=lambda x: x[0])

    _remove_reserved_rows(ws, name_col)
    student_end = _find_student_end_row(ws, name_col)

    for r in range(2, student_end + 1):
        total_val = 0
        has_any = False
        for _, col in match_cols:
            v = ws.cell(r, col).value
            if v is not None and v != '':
                try:
                    total_val += int(v)
                    has_any = True
                except (ValueError, TypeError):
                    pass
        ws.cell(r, total_col).value = total_val if has_any else None

    _sort_data_rows(ws, header_row, student_end, total_col, reverse=True)

    total_r = student_end + 1
    lead_total_r = student_end + 2
    for mn, col in match_cols:
        s_err = 0
        err_has = False
        for r in range(header_row + 1, student_end + 1):
            v = ws.cell(r, col).value
            if v is not None and v != '':
                try:
                    s_err += int(v)
                    err_has = True
                except (ValueError, TypeError):
                    pass
        ws.cell(total_r, col).value = s_err if err_has else None

        s_lead = 0
        lead_has = False
        data_mn = all_data.get(mn, {})
        real_totals = _compute_lead_totals(data_mn)
        vt = {
            t['table_num'] for t in data_mn.get('tables', [])
            if t.get('table_num') is not None and is_valid_three_table(t)
        }
        for p in data_mn.get('personal_stats', []):
            tn = p.get('table_num')
            if tn is not None and tn not in vt:
                continue
            name = str(p.get('name', '')).strip()
            tv = real_totals.get(name)
            if tv is not None:
                try:
                    s_lead += int(tv)
                    lead_has = True
                except (ValueError, TypeError):
                    pass
        ws.cell(lead_total_r, col).value = s_lead if lead_has else None

    ws.cell(total_r, name_col, '总计')
    ws.cell(lead_total_r, name_col, '总首引次数')


def sync_score_summary(project_dir, match_num=None):
    from src.project import load_project_config

    cfg = load_project_config(project_dir)
    track_lead = cfg.get('track_opening_lead', True)
    lead_penalty = cfg.get('lead_penalty_imp', 1)
    need_lead_sheet = track_lead and lead_penalty > 0

    summary_path = Path(get_score_summary_path(project_dir))

    if not summary_path.exists():
        wb = Workbook()
        wb.remove(wb.active)
        wb.create_sheet('课堂打牌')
        wb.create_sheet('定约选择')
        if need_lead_sheet:
            wb.create_sheet('首引')
        wb.create_sheet('课后练习')
        wb.create_sheet('课后练习完成')
        _init_homework_sheets(wb)
        wb.save(str(summary_path))

    if match_num is not None:
        all_data = _collect_all_match_data(project_dir)
        if match_num not in all_data:
            return 0
        all_nums = sorted(all_data.keys())
        write_nums = [match_num]
        is_single = True
    else:
        all_data = _collect_all_match_data(project_dir)
        all_nums = sorted(all_data.keys())
        write_nums = all_nums
        is_single = False

    wb = load_workbook(str(summary_path))
    strip_excel_tables(wb)

    if need_lead_sheet and '首引' not in wb.sheetnames:
        wb.create_sheet('首引')

    _sync_table_play(wb, all_data, all_nums, write_nums, is_single)
    _sync_contract_rate(wb, all_data, all_nums, write_nums, is_single)
    if need_lead_sheet and '首引' in wb.sheetnames:
        _sync_lead_errors(wb, all_data, all_nums, write_nums, is_single)

    if not is_single:
        for name in ['课堂打牌', '定约选择']:
            ws = wb[name]
            _prune_extra_match_cols(ws, all_nums)
            apply_summary_format(ws, name)
        if need_lead_sheet and '首引' in wb.sheetnames:
            ws = wb['首引']
            _prune_extra_match_cols(ws, all_nums)
            apply_summary_format(ws, '首引')
        for name in ['课后练习', '课后练习完成']:
            if name in wb.sheetnames:
                apply_summary_format(wb[name], name)
    else:
        for name in ['课堂打牌', '定约选择']:
            apply_summary_format(wb[name], name)
        if need_lead_sheet and '首引' in wb.sheetnames:
            apply_summary_format(wb['首引'], '首引')
        for name in ['课后练习', '课后练习完成']:
            if name in wb.sheetnames:
                apply_summary_format(wb[name], name)

    _recompute_homework_totals(wb, project_dir)

    wb.save(str(summary_path))
    wb.close()
    return len(write_nums)


def _ensure_match_columns(ws, match_nums, header_row=1):
    last_valid_col = 0
    for c in range(ws.max_column, 0, -1):
        if ws.cell(header_row, c).value is not None:
            last_valid_col = c
            break

    existing = {}
    for c in range(1, last_valid_col + 1):
        h = ws.cell(header_row, c).value
        if h is not None:
            try:
                existing[int(h)] = c
            except (ValueError, TypeError):
                pass

    missing = [mn for mn in sorted(match_nums) if mn not in existing]
    if not missing:
        return existing

    full_order = sorted(list(existing.keys()) + missing)

    def calc_pos(mn, cur_existing):
        idx = full_order.index(mn)
        pos = None
        for i in range(idx - 1, -1, -1):
            if full_order[i] in cur_existing:
                pos = cur_existing[full_order[i]] + 1
                break
        if pos is None:
            for i in range(idx + 1, len(full_order)):
                if full_order[i] in cur_existing:
                    pos = cur_existing[full_order[i]]
                    break
        if pos is None:
            pos = last_valid_col + 1
        return pos

    pending = set(missing)
    while pending:
        best_mn = None
        best_pos = None
        for mn in pending:
            p = calc_pos(mn, existing)
            if best_pos is None or p > best_pos:
                best_pos = p
                best_mn = mn
        ws.insert_cols(best_pos)
        ws.cell(header_row, best_pos, best_mn)
        for k in list(existing.keys()):
            if existing[k] >= best_pos:
                existing[k] += 1
        existing[best_mn] = best_pos
        pending.remove(best_mn)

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


def _init_homework_sheets(wb):
    for name, last_col_header in [('课后练习', '正分次数'), ('课后练习完成', None)]:
        ws = wb[name]
        if name == '课后练习':
            ws.cell(1, 1, '课后')
            ws.cell(1, 2, '总分')
            ws.cell(1, 3, last_col_header)
        else:
            ws.cell(1, 1, '完成')
            ws.cell(1, 2, '总分')


def _ensure_homework_sheets(wb):
    if '课后练习' not in wb.sheetnames:
        wb.create_sheet('课后练习')
    if '课后练习完成' not in wb.sheetnames:
        wb.create_sheet('课后练习完成')

    ws1 = wb['课后练习']
    cur = ws1.cell(1, 1).value
    if cur is None or str(cur).strip() in ('列1', '', '姓名'):
        ws1.cell(1, 1, '课后')
    cur = ws1.cell(1, 2).value
    if cur is None or str(cur).strip() in ('列2', ''):
        ws1.cell(1, 2, '总分')

    ws2 = wb['课后练习完成']
    cur = ws2.cell(1, 1).value
    if cur is None or str(cur).strip() in ('列1', '', '姓名'):
        ws2.cell(1, 1, '完成')
    cur = ws2.cell(1, 2).value
    if cur is None or str(cur).strip() in ('列2', ''):
        ws2.cell(1, 2, '总分')


def _ensure_homework_column(ws, hw_num, header_row=1, skip_cols=2):
    for c in range(1, ws.max_column + 1):
        h = ws.cell(header_row, c).value
        if h is not None:
            try:
                if int(h) == hw_num:
                    return c
            except (ValueError, TypeError):
                pass
    last_header_col = skip_cols
    for c in range(skip_cols + 1, ws.max_column + 1):
        if ws.cell(header_row, c).value is not None:
            last_header_col = c
    new_col = last_header_col + 1
    ws.cell(header_row, new_col, hw_num)
    return new_col


def _clean_homework_residuals(ws, header_row=1, name_col=1):
    labels_to_remove = {'完成人数', '总计', '平均'}
    rows_to_delete = []
    for r in range(ws.max_row, header_row, -1):
        v = ws.cell(r, name_col).value
        if v is None or not str(v).strip() or str(v).strip() in labels_to_remove:
            rows_to_delete.append(r)
    for r in rows_to_delete:
        ws.delete_rows(r, 1)
    cols_to_delete = []
    for c in range(ws.max_column, 1, -1):
        h = ws.cell(header_row, c).value
        if h is None or not str(h).strip():
            has_data = False
            for r in range(header_row + 1, ws.max_row + 1):
                if ws.cell(r, c).value is not None:
                    has_data = True
                    break
            if not has_data:
                cols_to_delete.append(c)
    for c in cols_to_delete:
        ws.delete_cols(c, 1)


def parse_homework_file(xls_path):
    import xlrd

    wb = xlrd.open_workbook(xls_path)
    sh = wb.sheet_by_index(0)

    students = []
    has_nonzero_result = False

    for r in range(1, sh.nrows):
        nickname = str(sh.cell_value(r, 0)).strip()
        student_name = str(sh.cell_value(r, 1)).strip()
        class_name = str(sh.cell_value(r, 2)).strip()
        done_boards = sh.cell_value(r, 3)
        good_reviews = sh.cell_value(r, 4)
        result = sh.cell_value(r, 5)

        if not class_name:
            continue

        try:
            done_boards = int(float(done_boards)) if done_boards else 0
        except (ValueError, TypeError):
            done_boards = 0

        try:
            good_reviews = int(float(good_reviews)) if good_reviews else 0
        except (ValueError, TypeError):
            good_reviews = 0

        try:
            result = float(result) if result != '' else 0
        except (ValueError, TypeError):
            result = 0

        if result != 0:
            has_nonzero_result = True

        students.append({
            'name': class_name,
            'done_boards': done_boards,
            'good_reviews': good_reviews,
            'result': result,
        })

    mode = 'competition' if has_nonzero_result else 'goal'

    if mode == 'competition':
        positive = [(s['result'], i) for i, s in enumerate(students) if s['result'] > 0]
        positive.sort(key=lambda x: x[0], reverse=True)
        prev_score = None
        rank_base = 0
        for position, (score, idx) in enumerate(positive, start=1):
            if score != prev_score:
                rank_base = position
                prev_score = score
            if rank_base == 1:
                students[idx]['points'] = 3
            elif rank_base == 2:
                students[idx]['points'] = 2
            else:
                students[idx]['points'] = 1
        for s in students:
            if 'points' not in s:
                s['points'] = 0
    else:
        for s in students:
            if s['done_boards'] > 0 and s['good_reviews'] >= s['done_boards'] * 2:
                s['points'] = 1
            else:
                s['points'] = 0

    return mode, students


def import_homework_to_summary(project_dir, xls_path, homework_num, total_boards):
    from openpyxl import load_workbook as _load

    mode, students = parse_homework_file(xls_path)
    summary_path = Path(get_score_summary_path(project_dir))

    if not summary_path.exists():
        raise FileNotFoundError('汇总表不存在，请先同步比赛数据')

    wb = _load(str(summary_path))
    strip_excel_tables(wb)
    _ensure_homework_sheets(wb)

    _write_homework_points(wb, homework_num, students)
    _write_homework_completion(wb, homework_num, students, total_boards)

    for name in ['课后练习', '课后练习完成']:
        apply_summary_format(wb[name], name)

    wb.save(str(summary_path))
    wb.close()

    return mode, len(students)


def remove_homework_from_summary(project_dir, homework_num):
    from openpyxl import load_workbook as _load

    summary_path = Path(get_score_summary_path(project_dir))

    if not summary_path.exists():
        raise FileNotFoundError('汇总表不存在')

    wb = _load(str(summary_path))
    strip_excel_tables(wb)
    _ensure_homework_sheets(wb)

    for sheet_name in ['课后练习', '课后练习完成']:
        ws = wb[sheet_name]
        header_row = 1
        hw_col = None
        for c in range(1, ws.max_column + 1):
            h = ws.cell(header_row, c).value
            if h is not None:
                try:
                    if int(h) == homework_num:
                        hw_col = c
                        break
                except (ValueError, TypeError):
                    continue
        if hw_col is None:
            continue

        finish_row = None
        for r in range(2, ws.max_row + 1):
            v = ws.cell(r, 1).value
            if v and str(v).strip() == '完成人数':
                finish_row = r
                break

        end_row = finish_row if finish_row else ws.max_row
        for r in range(2, end_row + 1):
            ws.cell(r, hw_col).value = None

    _recalc_homework_points_summary(wb)
    _recalc_homework_completion_summary(wb)

    for name in ['课后练习', '课后练习完成']:
        apply_summary_format(wb[name], name)

    wb.save(str(summary_path))
    wb.close()


def _recalc_homework_points_summary(wb):
    ws = wb['课后练习']
    name_col = 1
    total_col = 2
    header_row = 1
    _clean_homework_residuals(ws, header_row, name_col)

    last_col = None
    for c in range(1, ws.max_column + 1):
        if ws.cell(header_row, c).value == '正分次数':
            last_col = c
            break

    student_end = ws.max_row

    for r in range(2, student_end + 1):
        name = ws.cell(r, name_col).value
        if not name:
            continue
        total_val = 0
        positive_count = 0
        for c in range(3, ws.max_column + 1):
            h = ws.cell(header_row, c).value
            if h is None:
                continue
            try:
                col_num = int(h)
            except (ValueError, TypeError):
                continue
            if c == last_col:
                continue
            v = ws.cell(r, c).value
            if v is not None:
                try:
                    iv = int(v)
                    total_val += iv
                    if iv > 0:
                        positive_count += 1
                except (ValueError, TypeError):
                    pass
        ws.cell(r, total_col, total_val)
        if last_col:
            ws.cell(r, last_col, positive_count)

    _sort_data_rows(ws, header_row, student_end, total_col, reverse=True)


def _recalc_homework_completion_summary(wb):
    ws = wb['课后练习完成']
    name_col = 1
    total_col = 2
    header_row = 1
    _clean_homework_residuals(ws, header_row, name_col)

    student_end = ws.max_row

    total_boards = None
    for r in range(header_row + 1, student_end + 1):
        for c in range(3, ws.max_column + 1):
            v = ws.cell(r, c).value
            if v is not None:
                try:
                    iv = int(v)
                    if 4 <= iv <= 16:
                        total_boards = iv
                        break
                except (ValueError, TypeError):
                    pass
        if total_boards:
            break
    if total_boards is None:
        total_boards = 8

    completion_count = {}
    for c in range(3, ws.max_column + 1):
        h = ws.cell(header_row, c).value
        if h is None:
            continue
        try:
            col_num = int(h)
        except (ValueError, TypeError):
            continue
        cnt = 0
        for r in range(header_row + 1, student_end + 1):
            v = ws.cell(r, c).value
            if v is not None:
                try:
                    if int(v) == total_boards:
                        cnt += 1
                except (ValueError, TypeError):
                    pass
        completion_count[col_num] = cnt

    for r in range(header_row + 1, student_end + 1):
        name = ws.cell(r, name_col).value
        if not name:
            continue
        total_val = 0
        for c in range(3, ws.max_column + 1):
            h = ws.cell(header_row, c).value
            if h is None:
                continue
            try:
                col_num = int(h)
            except (ValueError, TypeError):
                continue
            v = ws.cell(r, c).value
            if v is not None:
                try:
                    if int(v) == total_boards:
                        total_val += 1
                except (ValueError, TypeError):
                    pass
        ws.cell(r, total_col, total_val)

    _sort_data_rows(ws, header_row, student_end, total_col, reverse=True)

    finish_row = ws.max_row + 1
    ws.cell(finish_row, name_col, '完成人数')
    for c in range(3, ws.max_column + 1):
        h = ws.cell(header_row, c).value
        if h is None:
            continue
        try:
            col_num = int(h)
        except (ValueError, TypeError):
            continue
        ws.cell(finish_row, c, completion_count.get(col_num, 0))


def _write_homework_points(wb, hw_num, students):
    ws = wb['课后练习']
    name_col = 1
    total_col = 2
    last_col_header = '正分次数'
    header_row = 1
    _clean_homework_residuals(ws, header_row, name_col)

    last_col = None
    for c in range(1, ws.max_column + 1):
        if ws.cell(header_row, c).value == last_col_header:
            last_col = c
            break
    if last_col is None:
        last_col = ws.max_column + 1
        ws.cell(header_row, last_col, last_col_header)

    hw_col = _ensure_homework_column(ws, hw_num, header_row, skip_cols=2)

    name_to_row = {}
    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, name_col).value
        if name and str(name).strip():
            name_to_row[str(name).strip()] = r

    for s in students:
        name = s['name']
        if name in name_to_row:
            r = name_to_row[name]
        else:
            r = ws.max_row + 1
            ws.cell(r, name_col, name)
            name_to_row[name] = r
        if s['points'] > 0:
            ws.cell(r, hw_col, s['points'])
        else:
            ws.cell(r, hw_col).value = None

    for name, r in name_to_row.items():
        total_val = 0
        positive_count = 0
        for c in range(3, ws.max_column + 1):
            h = ws.cell(header_row, c).value
            if h is None:
                continue
            try:
                col_num = int(h)
            except (ValueError, TypeError):
                continue
            if c == last_col:
                continue
            v = ws.cell(r, c).value
            if v is not None:
                try:
                    iv = int(v)
                    total_val += iv
                    if iv > 0:
                        positive_count += 1
                except (ValueError, TypeError):
                    pass
        ws.cell(r, total_col, total_val)
        ws.cell(r, last_col, positive_count)

    _sort_data_rows(ws, header_row, ws.max_row, total_col, reverse=True)


def _write_homework_completion(wb, hw_num, students, total_boards):
    ws = wb['课后练习完成']
    name_col = 1
    total_col = 2
    header_row = 1
    _clean_homework_residuals(ws, header_row, name_col)

    hw_col = _ensure_homework_column(ws, hw_num, header_row, skip_cols=2)

    name_to_row = {}
    for r in range(header_row + 1, ws.max_row + 1):
        name = ws.cell(r, name_col).value
        if name and str(name).strip():
            name_to_row[str(name).strip()] = r

    for s in students:
        name = s['name']
        if name in name_to_row:
            r = name_to_row[name]
        else:
            r = ws.max_row + 1
            ws.cell(r, name_col, name)
            name_to_row[name] = r
        if s['done_boards'] > 0:
            ws.cell(r, hw_col, s['done_boards'])
        else:
            ws.cell(r, hw_col).value = None

    completion_count = {}
    for c in range(3, ws.max_column + 1):
        h = ws.cell(header_row, c).value
        if h is None:
            continue
        try:
            completion_count[int(h)] = 0
        except (ValueError, TypeError):
            continue

    for name, r in name_to_row.items():
        total_val = 0
        for c in range(3, ws.max_column + 1):
            h = ws.cell(header_row, c).value
            if h is None:
                continue
            try:
                col_num = int(h)
            except (ValueError, TypeError):
                continue
            v = ws.cell(r, c).value
            if v is not None:
                try:
                    iv = int(v)
                    if iv == total_boards:
                        total_val += 1
                        if col_num in completion_count:
                            completion_count[col_num] += 1
                except (ValueError, TypeError):
                    pass
        ws.cell(r, total_col, total_val)

    student_end = ws.max_row
    _sort_data_rows(ws, header_row, student_end, total_col, reverse=True)

    finish_row = ws.max_row + 1
    ws.cell(finish_row, name_col, '完成人数')
    for c in range(3, ws.max_column + 1):
        h = ws.cell(header_row, c).value
        if h is None:
            continue
        try:
            col_num = int(h)
        except (ValueError, TypeError):
            continue
        ws.cell(finish_row, c, completion_count.get(col_num, 0))


_RESERVED_LABELS = {'平均', '总计', '完成人数', '总首引次数'}


def _find_student_end_row(ws, name_col=1):
    last = 1
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, name_col).value
        if v is not None and str(v).strip() not in _RESERVED_LABELS:
            last = r
    return last


def _remove_reserved_rows(ws, name_col=1):
    for r in range(ws.max_row, 1, -1):
        v = ws.cell(r, name_col).value
        if v is not None and str(v).strip() in _RESERVED_LABELS:
            ws.delete_rows(r, 1)


def _sync_table_play(wb, all_data, all_nums, write_nums, is_single):
    ws = wb['课堂打牌']
    header_row = 1
    rank_col = 1
    p1_col = 2
    p2_col = 3
    avg_col = 4

    match_col_map = _ensure_match_columns(ws, write_nums, header_row)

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

    pair_vps = {}
    for mn in write_nums:
        data = all_data[mn]
        for t in data['tables']:
            if t.get('settle_boards', 0) <= 0:
                continue
            ns_key = _pair_key(t.get('north'), t.get('south'))
            ew_key = _pair_key(t.get('east'), t.get('west'))
            if ns_key:
                pair_vps.setdefault(ns_key, {})[mn] = t['ns_vp']
            if ew_key:
                pair_vps.setdefault(ew_key, {})[mn] = t['ew_vp']

    stale_keys = [key for key in pairs if key not in pair_vps]
    for key in stale_keys:
        r = pairs.pop(key)
        for c in range(1, ws.max_column + 1):
            ws.cell(r, c).value = None

    for key in pair_vps:
        if key not in pairs:
            new_r = ws.max_row + 1
            while ws.cell(new_r, p1_col).value is not None or ws.cell(new_r, p2_col).value is not None:
                new_r += 1
            ws.cell(new_r, p1_col, key[0])
            ws.cell(new_r, p2_col, key[1])
            pairs[key] = new_r
            user_excluded.add(key)

    for key, r in pairs.items():
        vps_map = pair_vps.get(key, {})
        for mn in write_nums:
            col = match_col_map[mn]
            ws.cell(r, col).value = vps_map.get(mn)

        if key in user_excluded:
            ws.cell(r, avg_col).value = None
            continue

        count = 0
        sum_v = 0.0
        for mn in all_nums:
            col = match_col_map.get(mn)
            if col is None:
                continue
            v = ws.cell(r, col).value
            if v is not None:
                try:
                    fv = float(v)
                    count += 1
                    sum_v += fv
                except (ValueError, TypeError):
                    pass
        avg_val = round(sum_v / count, 2) if count > 0 else None
        ws.cell(r, avg_col).value = avg_val

    pair_max_row = max(pairs.values()) if pairs else header_row
    _sort_data_rows(ws, header_row, pair_max_row, avg_col, reverse=True)

    partner_header = '搭档次数'
    partner_col = None
    for c in range(1, ws.max_column + 1):
        if ws.cell(header_row, c).value == partner_header:
            partner_col = c
            break
    if partner_col is None:
        partner_col = avg_col + 1
        while ws.cell(header_row, partner_col).value is not None:
            partner_col += 1
        ws.cell(header_row, partner_col, partner_header)

    for key, r in pairs.items():
        count = 0
        for mn in all_nums:
            col = match_col_map.get(mn)
            if col is None:
                continue
            v = ws.cell(r, col).value
            if v is not None:
                try:
                    float(v)
                    count += 1
                except (ValueError, TypeError):
                    pass
        ws.cell(r, partner_col, count)

    rank = 1
    for r in range(header_row + 1, pair_max_row + 1):
        avg_val = ws.cell(r, avg_col).value
        if avg_val is not None:
            ws.cell(r, rank_col, rank)
            rank += 1
        else:
            ws.cell(r, rank_col).value = None


def _sync_contract_rate(wb, all_data, all_nums, write_nums, is_single):
    ws = wb['定约选择']
    name_col = 1
    avg_col = 2
    header_row = 1

    ws.cell(header_row, name_col, '定约')

    match_col_map = _ensure_match_columns(ws, write_nums, header_row)

    students = {}
    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, name_col).value
        if name and str(name).strip() not in _RESERVED_LABELS:
            students[str(name).strip()] = r

    for mn in write_nums:
        data = all_data[mn]
        valid_tables = {
            t['table_num'] for t in data['tables']
            if t.get('table_num') is not None and is_valid_three_table(t)
        }
        for p in data['personal_stats']:
            tn = p.get('table_num')
            if tn is not None and tn not in valid_tables:
                continue
            name = str(p.get('name', '')).strip()
            if name and name not in students:
                new_r = ws.max_row + 1
                ws.cell(new_r, name_col, name)
                students[name] = new_r

    student_rates = {}
    for mn in write_nums:
        data = all_data[mn]
        valid_tables = {
            t['table_num'] for t in data['tables']
            if t.get('table_num') is not None and is_valid_three_table(t)
        }
        for p in data['personal_stats']:
            tn = p.get('table_num')
            if tn is not None and tn not in valid_tables:
                continue
            name = str(p.get('name', '')).strip()
            rate = p.get('correct_rate')
            if name and name in students and rate is not None:
                student_rates.setdefault(name, {})[mn] = rate

    for name, r in students.items():
        rates_map = student_rates.get(name, {})
        for mn in write_nums:
            col = match_col_map[mn]
            ws.cell(r, col).value = rates_map.get(mn)

        vals = []
        for mn in all_nums:
            col = match_col_map.get(mn)
            if col is None:
                continue
            v = ws.cell(r, col).value
            if v is not None:
                try:
                    vals.append(float(v))
                except (ValueError, TypeError):
                    pass
        avg_val = round(sum(vals) / len(vals), 2) if vals else None
        ws.cell(r, avg_col).value = avg_val

    _remove_reserved_rows(ws, name_col)
    student_max_row = _find_student_end_row(ws, name_col)

    _sort_data_rows(ws, header_row, student_max_row, avg_col, reverse=True)
    student_max_row = _find_student_end_row(ws, name_col)

    total_r = student_max_row + 1
    for mn in all_nums:
        col = match_col_map.get(mn)
        if col is None:
            continue
        col_vals = []
        for r in students.values():
            v = ws.cell(r, col).value
            if v is not None and v != '':
                try:
                    col_vals.append(float(v))
                except (ValueError, TypeError):
                    pass
        avg_val = round(sum(col_vals) / len(col_vals), 2) if col_vals else None
        ws.cell(total_r, col).value = avg_val
    ws.cell(total_r, name_col, '平均')


def _compute_lead_totals(match_data):
    """从 boards 真实统计每个学生的首引次数（lead_ok != 'bad_hand'，含 None 视为正确）"""
    from collections import defaultdict
    totals = defaultdict(int)
    seq = ['N', 'E', 'S', 'W']
    tables_by_num = {t['table_num']: t for t in match_data.get('tables', [])}

    for bnum, board in match_data.get('boards', {}).items():
        lead_seat = seq[(bnum - 1) % 4]
        for tnum, tr in board.get('table_rows', {}).items():
            if tr.get('skip'):
                continue
            if tr.get('lead_ok') == 'bad_hand':
                continue
            t_info = tables_by_num.get(tnum)
            if not t_info:
                continue
            seat_map = {'N': t_info.get('north'), 'S': t_info.get('south'),
                        'E': t_info.get('east'), 'W': t_info.get('west')}
            name = seat_map.get(lead_seat)
            if name:
                totals[str(name).strip()] += 1
    return dict(totals)


def _sync_lead_errors(wb, all_data, all_nums, write_nums, is_single):
    ws = wb['首引']
    name_col = 1
    total_col = 2
    header_row = 1

    ws.cell(header_row, name_col, '首引')
    ws.cell(header_row, total_col, '总错误数')

    match_col_map = _ensure_match_columns(ws, write_nums, header_row)

    students = {}
    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, name_col).value
        if name and str(name).strip() not in _RESERVED_LABELS:
            students[str(name).strip()] = r

    for mn in write_nums:
        data = all_data[mn]
        valid_tables = {
            t['table_num'] for t in data['tables']
            if t.get('table_num') is not None and is_valid_three_table(t)
        }
        for p in data['personal_stats']:
            tn = p.get('table_num')
            if tn is not None and tn not in valid_tables:
                continue
            name = str(p.get('name', '')).strip()
            if name and name not in students:
                new_r = ws.max_row + 1
                ws.cell(new_r, name_col, name)
                students[name] = new_r

    student_errors = {}
    student_lead_total = {}
    for mn in write_nums:
        data = all_data[mn]
        valid_tables = {
            t['table_num'] for t in data['tables']
            if t.get('table_num') is not None and is_valid_three_table(t)
        }
        real_totals = _compute_lead_totals(data)
        for p in data['personal_stats']:
            tn = p.get('table_num')
            if tn is not None and tn not in valid_tables:
                continue
            name = str(p.get('name', '')).strip()
            err = p.get('lead_errors')
            if name and name in students:
                if err is not None:
                    student_errors.setdefault(name, {})[mn] = err
                lt = real_totals.get(name)
                if lt is not None:
                    student_lead_total.setdefault(name, {})[mn] = lt

    for name, r in students.items():
        errors_map = student_errors.get(name, {})
        lead_map = student_lead_total.get(name, {})
        for mn in write_nums:
            col = match_col_map[mn]
            lt = lead_map.get(mn)
            if lt is not None and lt == 0:
                ws.cell(r, col).value = None
            else:
                ws.cell(r, col).value = errors_map.get(mn)

        total_val = 0
        has_any = False
        for mn in all_nums:
            col = match_col_map.get(mn)
            if col is None:
                continue
            v = ws.cell(r, col).value
            if v is not None and v != '':
                try:
                    total_val += int(v)
                    has_any = True
                except (ValueError, TypeError):
                    pass
        ws.cell(r, total_col).value = total_val if has_any else None

    _remove_reserved_rows(ws, name_col)
    student_max_row = _find_student_end_row(ws, name_col)

    _sort_data_rows(ws, header_row, student_max_row, total_col, reverse=True)
    student_max_row = _find_student_end_row(ws, name_col)

    total_r = student_max_row + 1
    lead_total_r = student_max_row + 2

    for mn in all_nums:
        col = match_col_map.get(mn)
        if col is None:
            continue
        s_err = 0
        err_has = False
        for r in range(header_row + 1, student_max_row + 1):
            v = ws.cell(r, col).value
            if v is not None and v != '':
                try:
                    s_err += int(v)
                    err_has = True
                except (ValueError, TypeError):
                    pass
        ws.cell(total_r, col).value = s_err if err_has else None

        s_lead = 0
        lead_has = False
        data_mn = all_data.get(mn, {})
        real_totals = _compute_lead_totals(data_mn)
        vt = {
            t['table_num'] for t in data_mn.get('tables', [])
            if t.get('table_num') is not None and is_valid_three_table(t)
        }
        for p in data_mn.get('personal_stats', []):
            tn = p.get('table_num')
            if tn is not None and tn not in vt:
                continue
            name = str(p.get('name', '')).strip()
            tv = real_totals.get(name)
            if tv is not None:
                try:
                    s_lead += int(tv)
                    lead_has = True
                except (ValueError, TypeError):
                    pass
        ws.cell(lead_total_r, col).value = s_lead if lead_has else None

    ws.cell(total_r, name_col, '总计')
    ws.cell(lead_total_r, name_col, '总首引次数')


def _recompute_homework_totals(wb, project_dir):
    try:
        from src.project import load_project_config
        cfg = load_project_config(project_dir)
        total_boards = cfg.get('hw_total_boards', 8)
    except Exception:
        total_boards = 8

    if '课后练习' in wb.sheetnames:
        ws = wb['课后练习']
        header_row = 1
        _clean_homework_residuals(ws, header_row, 1)

        last_col = None
        hw_cols = []
        for c in range(1, ws.max_column + 1):
            h = ws.cell(header_row, c).value
            if h is None:
                continue
            s = str(h).strip()
            if s == '正分次数':
                last_col = c
            elif s.isdigit():
                hw_cols.append((int(s), c))
        hw_cols.sort(key=lambda x: x[0])

        for r in range(header_row + 1, ws.max_row + 1):
            name = ws.cell(r, 1).value
            if not name:
                continue
            total_val = 0
            positive_count = 0
            for _, col in hw_cols:
                v = ws.cell(r, col).value
                if v is not None:
                    try:
                        iv = int(v)
                        total_val += iv
                        if iv > 0:
                            positive_count += 1
                    except (ValueError, TypeError):
                        pass
            ws.cell(r, 2, total_val)
            if last_col:
                ws.cell(r, last_col, positive_count)

        _sort_data_rows(ws, header_row, ws.max_row, 2, reverse=True)

    if '课后练习完成' in wb.sheetnames:
        ws = wb['课后练习完成']
        header_row = 1
        _clean_homework_residuals(ws, header_row, 1)

        hw_cols = []
        for c in range(3, ws.max_column + 1):
            h = ws.cell(header_row, c).value
            if h is not None:
                try:
                    hw_cols.append((int(h), c))
                except (ValueError, TypeError):
                    pass
        hw_cols.sort(key=lambda x: x[0])

        for r in range(header_row + 1, ws.max_row + 1):
            name = ws.cell(r, 1).value
            if not name:
                continue
            done_count = 0
            for _, col in hw_cols:
                v = ws.cell(r, col).value
                if v is not None:
                    try:
                        if int(v) == total_boards:
                            done_count += 1
                    except (ValueError, TypeError):
                        pass
            ws.cell(r, 2, done_count)

        _sort_data_rows(ws, header_row, ws.max_row, 2, reverse=True)

        finish_row = ws.max_row + 1
        ws.cell(finish_row, 1, '完成人数')
        for _, col in hw_cols:
            col_count = 0
            for r in range(header_row + 1, ws.max_row):
                name = ws.cell(r, 1).value
                if not name or str(name).strip() in ('完成人数',):
                    continue
                v = ws.cell(r, col).value
                if v is not None:
                    try:
                        if int(v) == total_boards:
                            col_count += 1
                    except (ValueError, TypeError):
                        pass
            ws.cell(finish_row, col, col_count)