import os
import re
from collections import Counter

from openpyxl import load_workbook

from .formats import DIRS, lead_seat, declarer_by_board
from .result_parser import (
    _detect_format, _parse_contract_part, _parse_full_contract,
    _strip_penalty_desc, _normalize_old_penalties, _has_result_suffix,
)
from .contract import calc_score, calc_imp, score_to_trick_diff, format_result_string
from .project import get_match_path, load_project_config
from .vp import guess_settle_boards


def load_match_data(project_dir, match_number):
    match_path = get_match_path(project_dir, match_number)
    if not os.path.exists(match_path):
        return None

    from collections import Counter

    wb = load_workbook(match_path, data_only=True)
    data = {
        'number': match_number,
        'path': match_path,
        'tables': [],
        'boards': {},
        'penalties': [],
        'personal_stats': [],
        'contract_correct_bonus': None,
    }

    ws = wb['成绩']
    header_row = None
    for r in range(1, min(ws.max_row + 1, 10)):
        if str(ws.cell(r, 1).value).strip() == '桌号':
            header_row = r
            break

    grade_col_map = {}
    if header_row:
        for c in range(1, ws.max_column + 1):
            h = ws.cell(header_row, c).value
            if h:
                grade_col_map[str(h).strip()] = c

    data['_is_old_format'] = _detect_format(ws, wb.sheetnames, wb)

    col_north = grade_col_map.get('北') or 2
    col_south = grade_col_map.get('南') or 4
    col_east = grade_col_map.get('东') or 6
    col_west = grade_col_map.get('西') or 8
    col_grade_ns_adj = grade_col_map.get('南北调整分')
    col_grade_ew_adj = grade_col_map.get('东西调整分')
    col_grade_ns_imp = grade_col_map.get('南北IMP')
    col_grade_ew_imp = grade_col_map.get('东西IMP')
    col_grade_ns_vp = grade_col_map.get('南北VP')
    col_grade_ew_vp = grade_col_map.get('东西VP')
    col_grade_done = grade_col_map.get('完成牌数')
    col_grade_settle = grade_col_map.get('结算副数')
    col_grade_start_board = grade_col_map.get('起始牌号')

    def _cell_val(r, col, default=None):
        if not col:
            return default
        v = ws.cell(r, col).value
        return v if v is not None else default

    def _valid_name(v):
        if v is None:
            return False
        s = str(v).strip()
        if not s:
            return False
        if 'DIV/0' in s or 'VALUE' in s or 'REF' in s:
            return False
        return True

    data['_raw_adj_for_bonus'] = {}

    if header_row:
        for r in range(header_row + 1, ws.max_row + 1):
            a_val = ws.cell(r, 1).value
            if isinstance(a_val, int):
                north = ws.cell(r, col_north).value or ''
                south = ws.cell(r, col_south).value or ''
                east = ws.cell(r, col_east).value or ''
                west = ws.cell(r, col_west).value or ''
                if not any(_valid_name(x) for x in [north, south, east, west]):
                    continue
                try:
                    orig_ns_imp = int(_cell_val(r, col_grade_ns_imp, 0) or 0)
                except (ValueError, TypeError):
                    orig_ns_imp = 0
                try:
                    orig_ew_imp = int(_cell_val(r, col_grade_ew_imp, 0) or 0)
                except (ValueError, TypeError):
                    orig_ew_imp = 0

                done_boards_raw = _cell_val(r, col_grade_done)
                try:
                    done_boards = int(done_boards_raw) if done_boards_raw is not None else None
                except (ValueError, TypeError):
                    done_boards = None

                start_board_val = _cell_val(r, col_grade_start_board, '')

                name_count = sum(1 for n in [north, south, east, west] if _valid_name(n))
                is_three = name_count == 3

                if is_three:
                    orig_ns_vp = None
                    orig_ew_vp = None
                    settle_boards = 0
                    settle_boards_raw = None
                else:
                    try:
                        orig_ns_vp = float(_cell_val(r, col_grade_ns_vp, 0) or 0)
                    except (ValueError, TypeError):
                        orig_ns_vp = 10.0
                    try:
                        orig_ew_vp = float(_cell_val(r, col_grade_ew_vp, 0) or 0)
                    except (ValueError, TypeError):
                        orig_ew_vp = 10.0

                    settle_boards_raw = _cell_val(r, col_grade_settle)
                    if settle_boards_raw is None:
                        settle_boards = 0
                    elif isinstance(settle_boards_raw, (int, float)):
                        settle_boards = int(settle_boards_raw)
                    else:
                        settle_boards = guess_settle_boards(
                            orig_ns_imp, orig_ew_imp, orig_ns_vp, orig_ew_vp,
                            done_boards=done_boards,
                        )

                try:
                    raw_ns_adj = int(_cell_val(r, col_grade_ns_adj, 0) or 0)
                except (ValueError, TypeError):
                    raw_ns_adj = 0
                try:
                    raw_ew_adj = int(_cell_val(r, col_grade_ew_adj, 0) or 0)
                except (ValueError, TypeError):
                    raw_ew_adj = 0
                data['_raw_adj_for_bonus'][a_val] = (raw_ns_adj, raw_ew_adj)

                table = {
                    'table_num': a_val,
                    'north': north,
                    'south': south,
                    'east': east,
                    'west': west,
                    'ns_vp': orig_ns_vp,
                    'ew_vp': orig_ew_vp,
                    'ns_adj': 0,
                    'ew_adj': 0,
                    'completed': done_boards or 0,
                    'settle_boards': settle_boards,
                    '_settle_manual': (settle_boards_raw is not None) and (settle_boards != done_boards),
                    'three_person': is_three,
                    'start_board': str(start_board_val).strip() if start_board_val else '',
                }
                data['tables'].append(table)
            elif isinstance(a_val, str) and a_val.strip():
                    s = a_val.strip()
                    bm = re.match(r'^定约正确加分\s*[:：]\s*(-?\d+)', s)
                    if bm:
                        data['contract_correct_bonus'] = int(bm.group(1))
                    else:
                        pm = re.match(r'^牌型表文件\s*[:：]\s*(.+)', s)
                        if pm:
                            data['pbn_path'] = pm.group(1).strip()
                        elif s not in ('NS调整分', 'EW调整分', 'NSVP', 'EWVP'):
                            data['penalties'].append(s)

    pstats_header = None
    for r in range(header_row + 1 if header_row else 1, ws.max_row + 1):
        if ws.cell(r, 2).value == '牌手':
            pstats_header = r
            break

    if pstats_header and header_row:
        hdr_c = str(ws.cell(pstats_header, 3).value or '').strip()
        hdr_d = str(ws.cell(pstats_header, 4).value or '').strip()
        hdr_e = str(ws.cell(pstats_header, 5).value or '').strip()
        hdr_f = str(ws.cell(pstats_header, 6).value or '').strip()

        has_new_cols = hdr_c in ('做庄数', '庄家数') or hdr_d in ('定约正确数', '正确数')

        col_declarer = 3 if has_new_cols else None
        col_ok_count = 4 if has_new_cols else None
        col_rate = 5 if has_new_cols else 3
        col_lead = 6 if has_new_cols else 4
        col_lead_total = 7 if (has_new_cols and ws.max_column >= 7) else None

        group_size = 0
        for r in range(header_row + 1, ws.max_row + 1):
            if isinstance(ws.cell(r, 1).value, int):
                group_size += 1
            else:
                break
        tables_count = len(data['tables'])
        for p_idx, pos in enumerate(['N', 'S', 'E', 'W']):
            tn = 1
            start = pstats_header + 1 + p_idx * group_size
            for row_offset in range(group_size):
                r = start + row_offset
                name_val = ws.cell(r, 2).value
                if not isinstance(name_val, str) or not name_val.strip():
                    continue
                if tn > tables_count:
                    break
                declarer_count = None
                contract_ok_count = None
                correct_rate = None
                lead_errors = 0

                lead_total = 0
                if has_new_cols:
                    try:
                        declarer_count = int(ws.cell(r, col_declarer).value or 0)
                    except (ValueError, TypeError):
                        declarer_count = 0
                    try:
                        contract_ok_count = int(ws.cell(r, col_ok_count).value or 0)
                    except (ValueError, TypeError):
                        contract_ok_count = 0
                    try:
                        raw_rate = ws.cell(r, col_rate).value
                        if isinstance(raw_rate, (int, float)):
                            correct_rate = float(raw_rate)
                        elif isinstance(raw_rate, str):
                            s = raw_rate.strip().rstrip('%')
                            correct_rate = float(s) / 100 if s else None
                    except (ValueError, TypeError):
                        correct_rate = None
                    try:
                        lead_errors = int(ws.cell(r, col_lead).value or 0)
                    except (ValueError, TypeError):
                        lead_errors = 0
                    if col_lead_total is not None:
                        try:
                            lead_total = int(ws.cell(r, col_lead_total).value or 0)
                        except (ValueError, TypeError):
                            lead_total = 0
                else:
                    try:
                        raw_rate = ws.cell(r, col_rate).value
                        if isinstance(raw_rate, (int, float)):
                            correct_rate = float(raw_rate)
                        elif isinstance(raw_rate, str):
                            s = raw_rate.strip().rstrip('%')
                            correct_rate = float(s) / 100 if s else None
                    except (ValueError, TypeError):
                        correct_rate = None
                    try:
                        lead_errors = int(ws.cell(r, col_lead).value or 0)
                    except (ValueError, TypeError):
                        lead_errors = 0

                data['personal_stats'].append({
                    'table_num': tn,
                    'position': pos,
                    'name': name_val.strip(),
                    'declarer_count': declarer_count,
                    'contract_ok_count': contract_ok_count,
                    'correct_rate': correct_rate,
                    'lead_errors': lead_errors,
                    'lead_total': lead_total,
                })
                tn += 1

    is_old_fmt = data.get('_is_old_format') == 'old'

    for sn in wb.sheetnames:
        if not sn.isdigit():
            continue
        board_num = int(sn)
        ws2 = wb[sn]

        header_row2 = 1
        col_map = {}
        for c in range(1, ws2.max_column + 1):
            h = ws2.cell(header_row2, c).value
            if h:
                col_map[str(h).strip()] = c

        col_table = col_map.get('桌号', 1)
        col_score = col_map.get('分数', 2)
        col_std_score = col_map.get('标准分', 3)
        col_contract_header = col_map.get('定约', col_map.get(col_std_score + 3 if col_std_score else 6, None))
        col_contract = col_contract_header if col_contract_header else (col_std_score + 3 if col_std_score else 6)
        col_lead = col_map.get('首引', 7)
        col_correct = col_map.get('定约正确', 8)
        col_lead_ok = col_map.get('首引检查', None)

        std_raw_val = ws2.cell(header_row2, col_contract).value
        std_raw = '' if std_raw_val is None else str(std_raw_val).strip()
        if std_raw in ('定约',):
            std_raw = ''
        try:
            std_score = int(ws2.cell(header_row2 + 1, col_std_score).value) if col_std_score and ws2.cell(header_row2 + 1, col_std_score).value is not None else None
        except (ValueError, TypeError):
            std_score = None

        std_parsed = _parse_contract_part(std_raw)
        is_declarer_placeholder = (not is_old_fmt and len(std_raw) == 1 and std_raw in ('N', 'E', 'S', 'W'))

        std_full = ''
        std_raw_clean = ''
        if std_parsed is not None:
            std_raw_clean = std_raw
            std_full = std_raw
            if not _has_result_suffix(std_raw) and std_score is not None:
                decl, level, suit = std_parsed
                td = score_to_trick_diff(level, suit, std_score, decl)
                if td is not None:
                    std_full = format_result_string(decl, level, suit, td)
        elif is_declarer_placeholder:
            std_raw_clean = std_raw

        has_table_row = False
        for r in range(header_row2 + 1, ws2.max_row + 1):
            tn = ws2.cell(r, col_table).value
            if isinstance(tn, int):
                has_table_row = True
                break

        if is_old_fmt:
            if std_parsed is None:
                continue
        else:
            if std_parsed is None and not is_declarer_placeholder and not has_table_row:
                continue

        board_info = {
            'board_num': board_num,
            'std_contract_raw': std_raw_clean,
            'std_contract_full': std_full,
            'std_score': std_score,
            'table_rows': {},
            '_has_lead_ok_col': col_lead_ok is not None,
        }

        for r in range(header_row2 + 1, ws2.max_row + 1):
            tn = ws2.cell(r, col_table).value
            if not isinstance(tn, int):
                continue

            ci = str(ws2.cell(r, col_contract).value or '').strip()

            raw_lead = str(ws2.cell(r, col_lead).value or '').strip() if col_lead else ''
            lead = raw_lead
            if raw_lead and ' ' in raw_lead:
                lead = raw_lead.rsplit(' ', 1)[0]

            cell_font = ws2.cell(r, col_lead).font if col_lead else None
            is_red = False
            if not is_old_fmt and cell_font and cell_font.color and cell_font.color.type == 'rgb':
                rgb = getattr(cell_font.color, 'rgb', '') or ''
                if rgb.startswith('FF') and rgb[2:4] != rgb[4:6]:
                    is_red = rgb[2:4] in ('FF',) and rgb[4:6] < '80' and rgb[6:8] < '80'
                elif rgb.startswith('00') and len(rgb) == 8:
                    pass
                else:
                    try:
                        r_val = int(rgb[2:4], 16)
                        g_val = int(rgb[4:6], 16)
                        b_val = int(rgb[6:8], 16)
                        is_red = r_val > 180 and g_val < 120 and b_val < 120
                    except (ValueError, IndexError):
                        pass
            elif not is_old_fmt and cell_font and cell_font.color and cell_font.color.type == 'theme':
                theme = getattr(cell_font.color, 'theme', None)
                if theme is not None:
                    is_red = False

            lead_ok = None
            if col_lead_ok:
                raw_i = ws2.cell(r, col_lead_ok).value
                if raw_i is not None and str(raw_i).strip() != '':
                    s = str(raw_i).strip()
                    lead_ok = {'正确': 'ok', '错误': 'err', '手外': 'bad_hand',
                               'ok': 'ok', 'err': 'err', 'bad_hand': 'bad_hand'}.get(s, None)
            if lead_ok is None and is_red:
                lead_ok = 'bad_hand'

            row_data = {
                'table_num': tn,
                'contract_input': ci,
                'lead': lead,
                'lead_ok': lead_ok,
                'actual_score': None,
                'score_diff': None,
                'imp': None,
                'contract_correct': None,
                'skip': False,
            }

            cc_val = None
            if col_correct:
                raw_cc = ws2.cell(r, col_correct).value
                if raw_cc is not None and str(raw_cc).strip() != '':
                    try:
                        cc_int = int(raw_cc)
                        cc_val = '正确' if cc_int == 1 else '错误'
                    except (ValueError, TypeError):
                        s = str(raw_cc).strip()
                        cc_val = '正确' if s in ('正确', 'OK', 'ok') else '错误' if s in ('错误', 'err', '错误') else None
            if cc_val is None:
                if not ci or (len(ci) == 1 and ci in ('N', 'E', 'S', 'W')):
                    row_data['skip'] = True
                else:
                    inp_p = _parse_contract_part(ci)
                    if inp_p and std_parsed:
                        cc_val = '正确' if inp_p == std_parsed else '错误'
            row_data['contract_correct'] = cc_val

            if _has_result_suffix(ci):
                full = _parse_full_contract(ci)
                if full:
                    decl, level, suit, td = full
                    s = calc_score(level, suit, td)
                    if decl in ('E', 'W'):
                        s = -s
                    row_data['actual_score'] = s
                    if std_score is not None:
                        row_data['score_diff'] = s - std_score
                        row_data['imp'] = calc_imp(row_data['score_diff'])

            board_info['table_rows'][tn] = row_data

        data['boards'][board_num] = board_info

    if data['contract_correct_bonus'] is None:
        ns_correct_by_table = {}
        ew_correct_by_table = {}
        for bn, board_info in data['boards'].items():
            for tn, row in board_info.get('table_rows', {}).items():
                if row.get('contract_correct') != '正确':
                    continue
                ci = row.get('contract_input', '')
                if not ci:
                    continue
                decl = ci[0].upper()
                if decl in ('N', 'S'):
                    ns_correct_by_table[tn] = ns_correct_by_table.get(tn, 0) + 1
                elif decl in ('E', 'W'):
                    ew_correct_by_table[tn] = ew_correct_by_table.get(tn, 0) + 1
        bonus_candidates = []
        for tn, correct in ns_correct_by_table.items():
            adj_pair = data.get('_raw_adj_for_bonus', {}).get(tn, (0, 0))
            raw_adj = adj_pair[0] if isinstance(adj_pair, tuple) else adj_pair
            if correct > 0 and raw_adj > 0 and raw_adj % correct == 0:
                bonus_candidates.append(raw_adj // correct)
        for tn, correct in ew_correct_by_table.items():
            adj_pair = data.get('_raw_adj_for_bonus', {}).get(tn, (0, 0))
            raw_adj = adj_pair[1] if isinstance(adj_pair, tuple) else 0
            if correct > 0 and raw_adj > 0 and raw_adj % correct == 0:
                bonus_candidates.append(raw_adj // correct)
        if bonus_candidates:
            c = Counter(bonus_candidates)
            data['contract_correct_bonus'] = c.most_common(1)[0][0]
        else:
            data['contract_correct_bonus'] = 0

    data['_raw_adj_for_bonus'] = data.get('_raw_adj_for_bonus', {})

    for t in data['tables']:
        t['ns_adj'] = 0
        t['ew_adj'] = 0

    boards_count = len(data['boards'])
    if boards_count > 0 and boards_count % 4 == 0 and data.get('personal_stats'):
        all_no_lead_ok_col = all(
            not board_info.get('_has_lead_ok_col', False)
            for board_info in data['boards'].values()
        )
        if all_no_lead_ok_col and len(data['tables']) > 0:
            def _is_full_table(t):
                return all(str(t.get(k, '')).strip() for k in ['north', 'south', 'east', 'west'])
            all_four_person = all(_is_full_table(t) for t in data['tables'])

            if all_four_person:
                lead_count_per_pos = boards_count // 4

                lead_err_map = {}
                for ps in data['personal_stats']:
                    key = (ps.get('table_num'), ps.get('position'))
                    lead_err_map[key] = ps.get('lead_errors', 0) or 0

                for bn, board_info in data['boards'].items():
                    decl = declarer_by_board(bn)
                    lead_pos = lead_seat(decl)
                    table_rows = board_info.get('table_rows', {})
                    for tn, row in table_rows.items():
                        if row.get('skip'):
                            continue
                        current_lok = row.get('lead_ok')
                        if current_lok == 'bad_hand':
                            continue

                        key = (tn, lead_pos)
                        le = lead_err_map.get(key, 0)

                        if lead_count_per_pos == 1:
                            if le >= 1:
                                row['lead_ok'] = 'err'
                            elif le == 0 and current_lok is None:
                                row['lead_ok'] = None
                        else:
                            if le >= lead_count_per_pos:
                                row['lead_ok'] = 'err'
                            elif le == 0:
                                pass
                            else:
                                pass

    for board_info in data['boards'].values():
        board_info.pop('_has_lead_ok_col', None)

    wb.close()

    for table in data['tables']:
        if not table.get('three_person'):
            continue
        sb = str(table.get('start_board', '') or '').strip()
        if sb.isdigit():
            continue
        manual = {}
        for ps in data.get('personal_stats', []):
            if ps.get('table_num') != table.get('table_num'):
                continue
            name = ps.get('name', '')
            if not name:
                continue
            seat_names_here = {
                'N': str(table.get('north', '') or '').strip(),
                'S': str(table.get('south', '') or '').strip(),
                'E': str(table.get('east', '') or '').strip(),
                'W': str(table.get('west', '') or '').strip(),
            }
            seat_name_set = set(v for v in seat_names_here.values() if v)
            if name not in seat_name_set:
                continue
            manual[name] = {
                'declarer': ps.get('declarer_count', ''),
                'contract_ok': ps.get('contract_ok_count', ''),
                'lead_err': ps.get('lead_errors', ''),
            }
        if manual:
            table['_manual_pstats'] = manual

    return data