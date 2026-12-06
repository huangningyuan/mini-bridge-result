import os
import re
import tkinter as tk
from tkinter import ttk, messagebox

import openpyxl
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment

from .formats import (
    BOARD_FONT_SIZE, GRADE_FONT_SIZE, BOARD_COL_WIDTHS, GRADE_COL_WIDTHS,
)

DIRS = ['N', 'E', 'S', 'W']
PARTNER = {'N': 'S', 'S': 'N', 'E': 'W', 'W': 'E'}

_CN_NUM_MAP = {
    '零': 0, '〇': 0, '一': 1, '二': 2, '两': 2, '三': 3, '四': 4,
    '五': 5, '六': 6, '七': 7, '八': 8, '九': 9, '十': 10,
}


def _cn_to_int(s):
    if not s:
        return None
    s = s.strip()
    if s.isdigit():
        return int(s)
    if s in _CN_NUM_MAP:
        return _CN_NUM_MAP[s]
    m = re.match(r'^([一二两三四五六七八九])十([一二三四五六七八九]?)$', s)
    if m:
        tens = _CN_NUM_MAP[m.group(1)]
        ones = _CN_NUM_MAP[m.group(2)] if m.group(2) else 0
        return tens * 10 + ones
    m = re.match(r'^十([一二三四五六七八九])$', s)
    if m:
        return 10 + _CN_NUM_MAP[m.group(1)]
    m = re.match(r'^十$', s)
    if m:
        return 10
    m = re.match(r'^([一二两三四五六七八九])十$', s)
    if m:
        return _CN_NUM_MAP[m.group(1)] * 10
    return None


def _extract_table_nums(text):
    """从处罚文本中提取所有涉及的桌号，返回 [int, ...]。如 '第二、三桌...' -> [2, 3]。"""
    results = []
    seen = set()

    for m in re.finditer(r'第\s*([\d一二两三四五六七八九十，,、\s]+?)\s*桌', text):
        segment = m.group(1)
        for num_str in re.split(r'[、，,\s]+', segment):
            v = _cn_to_int(num_str)
            if v is not None and v not in seen:
                results.append(v)
                seen.add(v)

    for m in re.finditer(r'桌\s*([\d一二两三四五六七八九十]+)', text):
        v = _cn_to_int(m.group(1))
        if v is not None and v not in seen:
            results.append(v)
            seen.add(v)

    return sorted(results)


def _extract_penalty_scores(text):
    """从处罚文本中提取 NS/EW 调整分。返回 (ns_adj, ew_adj, has_side_marker, raw_single)。
    - has_side_marker=True 表示明确写了 NS/EW
    - raw_single 如果有单独的一个分值（如 -6），返回这个 int，否则 None
    """
    ns_m = re.search(r'(?:南北|NS)\s*([+-]?\d+)', text, re.IGNORECASE)
    ew_m = re.search(r'(?:东西|EW)\s*([+-]?\d+)', text, re.IGNORECASE)

    if ns_m or ew_m:
        ns_v = int(ns_m.group(1)) if ns_m else 0
        ew_v = int(ew_m.group(1)) if ew_m else 0
        return ns_v, ew_v, True, None

    without_table = re.sub(r'第?\s*\d+\s*[、，,]?\s*\d*\s*桌', '', text)
    nums = re.findall(r'[+-]?\d+', without_table)

    penalty_candidates = []
    for n in nums:
        try:
            v = int(n)
        except ValueError:
            continue
        if abs(v) >= 1 and abs(v) <= 50:
            penalty_candidates.append(v)

    if penalty_candidates:
        last = penalty_candidates[-1]
        return 0, 0, False, last

    return 0, 0, False, None


def _is_standard_contract_header(s):
    """判断某单元格值是否是"标准定约字符串"（旧数据每副牌 sheet 的定约列表头特征）。"""
    if not s or not isinstance(s, str):
        return False
    s = s.strip().upper()
    return bool(re.match(r'^[NESW]([1-7])([CDHNS]|NT)', s))


def _detect_format(grade_ws, board_sheet_names, workbook):
    """一次性识别 Excel 是旧格式（公式驱动）还是新格式（程序驱动）。
    返回 'old' 或 'new'。
    """
    for r in range(1, min(grade_ws.max_row + 1, 5)):
        h = str(grade_ws.cell(r, 1).value or '').strip()
        if h == '桌号':
            north_col = south_col = None
            for c in range(2, grade_ws.max_column + 1):
                hv = str(grade_ws.cell(r, c).value or '').strip()
                if hv == '北':
                    north_col = c
                elif hv == '南':
                    south_col = c
            if north_col and south_col and south_col != north_col + 1:
                return 'old'
            break

    has_contract_col = False
    has_lead_ok_col = False
    has_standard_contract_header = False
    for sn in board_sheet_names:
        if not sn.isdigit():
            continue
        ws = workbook[sn]
        hdr1 = str(ws.cell(1, 1).value or '')
        if hdr1 != '桌号':
            continue
        for c in range(1, ws.max_column + 1):
            hv = str(ws.cell(1, c).value or '').strip()
            if hv == '定约正确':
                has_contract_col = True
            elif hv == '首引检查':
                has_lead_ok_col = True
        hdr6 = str(ws.cell(1, 6).value or '').strip() if ws.max_column >= 6 else ''
        if _is_standard_contract_header(hdr6):
            has_standard_contract_header = True

    if has_standard_contract_header and not has_contract_col:
        return 'old'
    if has_contract_col and has_lead_ok_col:
        return 'new'

    return 'new'


def _strip_penalty_desc(line):
    """去掉处罚文本中的桌号前缀和 NS/EW 分值，只留描述部分。"""
    s = re.sub(r'^第\s*[\d一二两三四五六七八九十]+\s*[、，,]\s*[\d一二两三四五六七八九十]+\s*桌\s*[：: ]*', '', line)
    s = re.sub(r'^第\s*[\d一二两三四五六七八九十]+\s*桌\s*[：: ]*', '', s)
    s = re.sub(r'^[\d一二两三四五六七八九十]+\s*[、，,]\s*[\d一二两三四五六七八九十]+\s*桌\s*[：: ]*', '', s)
    s = re.sub(r'^桌\s*[\d一二两三四五六七八九十]+\s*[：: ]*', '', s)
    s = re.sub(r'(?:南北|NS)\s*[+-]?\d+', '', s, flags=re.IGNORECASE)
    s = re.sub(r'(?:东西|EW)\s*[+-]?\d+', '', s, flags=re.IGNORECASE)
    s = re.sub(r'[，,]\s*-?\d+\s*$', '', s).strip()
    return s


def _normalize_old_penalties(raw_penalties, tables_count, grade_auto_adj_info):
    """把旧格式的纯中文处罚文本一次性规范化成新格式（第X桌 [描述] NSx EWy）。
    - 多桌拆分
    - 单分值按 grade_auto_adj_info 的期望值推断方位
    - 补全 Excel 调整分列有值但没被覆盖的桌
    入参:
        raw_penalties: 旧格式处罚文本列表
        tables_count: 桌数
        grade_auto_adj_info: {tn: {'auto_ns', 'auto_ew', 'raw_ns', 'raw_ew', 'exp_ns', 'exp_ew'}}
    返回: 规范化后的处罚行列表
    """
    covered = {}
    for line in raw_penalties:
        table_nums = _extract_table_nums(line)
        if not table_nums:
            continue
        ns_v, ew_v, has_side, raw_single = _extract_penalty_scores(line)
        desc = _strip_penalty_desc(line)

        for tn in table_nums:
            if tn < 1 or tn > tables_count:
                continue
            if has_side:
                final_ns = ns_v
                final_ew = ew_v
            elif raw_single is not None:
                info = grade_auto_adj_info.get(tn, {})
                exp_ns = info.get('exp_ns', 0)
                exp_ew = info.get('exp_ew', 0)
                if exp_ns == raw_single and exp_ew == raw_single:
                    final_ns, final_ew = raw_single, raw_single
                elif exp_ns == raw_single and exp_ew == 0:
                    final_ns, final_ew = raw_single, 0
                elif exp_ew == raw_single and exp_ns == 0:
                    final_ns, final_ew = 0, raw_single
                else:
                    final_ns, final_ew = raw_single, raw_single
            else:
                continue

            if tn in covered:
                prev = covered[tn]
                prev[0] += final_ns
                prev[1] += final_ew
                if desc and prev[2] != desc:
                    prev[2] = prev[2] + '; ' + desc
            else:
                covered[tn] = [final_ns, final_ew, desc]

    result = []
    for tn in range(1, tables_count + 1):
        if tn in covered:
            final_ns, final_ew, desc = covered[tn]
        else:
            info = grade_auto_adj_info.get(tn, {})
            exp_ns = info.get('exp_ns', 0)
            exp_ew = info.get('exp_ew', 0)
            if exp_ns == 0 and exp_ew == 0:
                continue
            final_ns, final_ew = exp_ns, exp_ew
            desc = ''

        if final_ns == 0 and final_ew == 0:
            continue
        parts = [f'第{tn}桌']
        if desc:
            parts.append(desc)
        if final_ns != 0:
            parts.append(f'NS{final_ns}')
        if final_ew != 0:
            parts.append(f'EW{final_ew}')
        result.append(' '.join(parts))

    return result


def _pinyin_key(name):
    try:
        from pypinyin import lazy_pinyin
        return ''.join(lazy_pinyin(name))
    except Exception:
        return name

from .contract import calc_score, calc_imp, score_to_trick_diff, format_result_string
from .project import get_match_path, load_project_config
from .pbn_reader import lead_seat
from .vp import calc_vp, guess_settle_boards


def _parse_contract_part(s):
    """Parse only declarer+level+suit, ignore result suffix. Returns tuple or None."""
    m = re.match(r'^([NESW])([1-7])(C|D|H|S|NT)', s.strip().upper())
    if m:
        return m.group(1), int(m.group(2)), m.group(3)
    return None


def _has_result_suffix(s):
    return bool(re.search(r'[-+=]\d*$', s.strip().upper()))


def _parse_full_contract(s):
    """Parse full contract with result → (declarer, level, suit, trick_diff) or None."""
    s = s.strip().upper()
    m = re.match(r'^([NESW])([1-7])(C|D|H|S|NT)([-+=])(\d*)$', s)
    if not m:
        return None
    decl, level, suit, sign, tricks = m.groups()
    tricks = int(tricks) if tricks else 0
    if sign == '+':
        td = tricks
    elif sign == '=':
        td = 0
    else:
        td = -tricks
    return decl, int(level), suit, td


def parse_result_string(s):
    if not s:
        return None
    s = s.strip().upper()
    m = re.match(r'^([NESW])([1-7])([CDHNS]T?)([-+=])(\d*)$', s)
    if not m:
        return None
    declarer, level, suit, sign, tricks = m.groups()
    tricks = int(tricks) if tricks else 0
    if suit == 'T':
        suit = 'NT'
    return {
        'declarer': declarer,
        'level': int(level),
        'suit': suit,
        'sign': sign,
        'tricks': tricks,
        'pure_contract': declarer + level + suit,
    }


def declarer_by_board(board_num):
    return DIRS[(board_num - 1) % 4]


def lead_seat(declarer):
    return DIRS[(DIRS.index(declarer) + 1) % 4]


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
                try:
                    orig_ns_vp = float(_cell_val(r, col_grade_ns_vp, 0) or 0)
                except (ValueError, TypeError):
                    orig_ns_vp = 10.0
                try:
                    orig_ew_vp = float(_cell_val(r, col_grade_ew_vp, 0) or 0)
                except (ValueError, TypeError):
                    orig_ew_vp = 10.0

                done_boards_raw = _cell_val(r, col_grade_done)
                try:
                    done_boards = int(done_boards_raw) if done_boards_raw is not None else None
                except (ValueError, TypeError):
                    done_boards = None

                settle_boards_raw = _cell_val(r, col_grade_settle)
                if settle_boards_raw is not None and isinstance(settle_boards_raw, (int, float)):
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
                }
                data['tables'].append(table)
            elif isinstance(a_val, str) and a_val.strip():
                    s = a_val.strip()
                    bm = re.match(r'^定约正确加分\s*[:：]\s*(-?\d+)', s)
                    if bm:
                        data['contract_correct_bonus'] = int(bm.group(1))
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

        std_raw = str(ws2.cell(header_row2, col_contract).value or '').strip()
        try:
            std_score = int(ws2.cell(header_row2 + 1, col_std_score).value) if col_std_score and ws2.cell(header_row2 + 1, col_std_score).value is not None else None
        except (ValueError, TypeError):
            std_score = None

        std_parsed = _parse_contract_part(std_raw)
        is_declarer_placeholder = (not is_old_fmt and len(std_raw) == 1 and std_raw in ('N', 'E', 'S', 'W'))
        if std_parsed is None and not is_declarer_placeholder:
            continue

        std_full = std_raw
        if std_parsed and not _has_result_suffix(std_raw) and std_score is not None:
            decl, level, suit = std_parsed
            td = score_to_trick_diff(level, suit, std_score, decl)
            if td is not None:
                std_full = format_result_string(decl, level, suit, td)

        board_info = {
            'board_num': board_num,
            'std_contract_raw': std_raw,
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
    return data


class MatchEditorWindow(tk.Toplevel):
    def __init__(self, parent, project_dir, match_number):
        super().__init__(parent)
        self.title('比赛 %d - 成绩录入' % match_number)
        self.geometry('1100x750')
        self.project_dir = project_dir
        self.match_number = match_number
        self.cfg = load_project_config(project_dir)
        self.data = load_match_data(project_dir, match_number) or {
            'number': match_number,
            'path': get_match_path(project_dir, match_number),
            'tables': [],
            'boards': {},
            'penalties': [],
            'personal_stats': [],
            'contract_correct_bonus': None,
        }
        self.boards_count = len(self.data['boards'])
        self.tables_count = len(self.data['tables'])

        self.contract_correct_bonus = self.data.get('contract_correct_bonus')
        if self.contract_correct_bonus is None:
            from . import project as p
            self.contract_correct_bonus = p.get_last_match_bonus(project_dir)
            self.data['contract_correct_bonus'] = self.contract_correct_bonus
        from . import pbn_reader as pbn
        pbn_path = pbn.pbn_path_for_match(project_dir, match_number)
        self.pbn_boards = pbn.parse_pbn_file(pbn_path) if pbn_path else {}

        self.active_partners = self._load_active_partners()

        self._build_ui()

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

    def _is_active_pair(self, p1, p2):
        if not p1 or not p2:
            return True
        ap = self.active_partners
        return ap.get(p1) == p2 and ap.get(p2) == p1

    def _annotate_for_inactive_pair(self, n, s, e, w, three):
        n = str(n) if n is not None and n != '' else ''
        s = str(s) if s is not None and s != '' else ''
        e = str(e) if e is not None and e != '' else ''
        w = str(w) if w is not None and w != '' else ''
        is_four_person = not three and n and s and e and w
        if not is_four_person:
            return n, s, e, w
        ns_active = self._is_active_pair(n, s)
        ew_active = self._is_active_pair(e, w)
        if not ns_active:
            if n: n = n + ' ✗'
            if s: s = s + ' ✗'
        if not ew_active:
            if e: e = e + ' ✗'
            if w: w = w + ' ✗'
        return n, s, e, w

    def _auto_detect_bad_hand(self):
        from .pbn_reader import is_lead_out_of_hand
        changed = set()
        existing = set(p for p in self.data.get('penalties', []) if '首引牌张不在首攻人手中' in p)
        for bn in range(1, self.boards_count + 1):
            board_info = self.data['boards'].get(bn, {})
            pbn_board = self.pbn_boards.get(bn)
            if not pbn_board:
                continue
            table_rows = board_info.get('table_rows', {})
            for tn, row in table_rows.items():
                if row.get('skip'):
                    continue
                lok = row.get('lead_ok')
                if lok == 'bad_hand':
                    continue
                lead = row.get('lead', '') or ''
                ci = row.get('contract_input', '') or ''
                decl = ci[0] if ci and ci[0] in 'NESW' else ''
                if not decl or not lead:
                    continue
                if is_lead_out_of_hand(pbn_board, decl, lead):
                    row['lead_ok'] = 'bad_hand'
                    changed.add((bn, tn))
                    penalty_line = '第%d桌第%d副首引牌张不在首攻人手中，NS-1 EW-1' % (tn, bn)
                    if penalty_line not in existing:
                        self.data.setdefault('penalties', []).append(penalty_line)
                        existing.add(penalty_line)
        if changed:
            print('[自动检测] 发现 %d 处首引牌张不在首攻人手中，已标记为手外' % len(changed))
            for bn, tn in changed:
                self._refresh_board_tree_row(bn, tn)
                self._refresh_table_tree_row(tn, bn)

    def _auto_check_all_lead_ok(self):
        from .pbn_reader import is_lead_out_of_hand, lead_seat
        from .opening_lead import check_lead, load_rules_from_config
        from .contract import parse_declarer_result
        load_rules_from_config(self.cfg)
        changed = set()
        skipped = 0
        penalties = self.data.setdefault('penalties', [])
        for bn in range(1, self.boards_count + 1):
            board_info = self.data['boards'].get(bn, {})
            pbn_board = self.pbn_boards.get(bn)
            if not pbn_board:
                continue
            table_rows = board_info.get('table_rows', {})
            for tn, row in table_rows.items():
                if row.get('skip'):
                    continue
                lead = row.get('lead', '') or ''
                ci_raw = row.get('contract_input', '') or ''
                if not lead or not ci_raw:
                    skipped += 1
                    continue
                if len(ci_raw.strip()) == 1 and ci_raw.strip() in 'NESW':
                    skipped += 1
                    continue
                try:
                    decl, level, suit, _ = parse_declarer_result(ci_raw)
                except Exception:
                    skipped += 1
                    continue
                if not decl or decl not in 'NESW':
                    skipped += 1
                    continue
                if is_lead_out_of_hand(pbn_board, decl, lead):
                    new_val = 'bad_hand'
                else:
                    leader = lead_seat(decl)
                    leader_hand = pbn_board.get('deal', {}).get('hands', {}).get(leader, {})
                    if not leader_hand:
                        skipped += 1
                        continue
                    result, _ = check_lead(leader_hand, suit, lead)
                    new_val = result if result else 'ok'
                old_val = row.get('lead_ok')
                if old_val != new_val:
                    row['lead_ok'] = new_val
                    changed.add((bn, tn))
                    penalty_line = '第%d桌第%d副首引牌张不在首攻人手中，NS-1 EW-1' % (tn, bn)
                    if new_val == 'bad_hand':
                        if penalty_line not in penalties:
                            penalties.append(penalty_line)
                    elif old_val == 'bad_hand':
                        if penalty_line in penalties:
                            penalties.remove(penalty_line)
        if changed:
            for bn, tn in changed:
                self._refresh_board_tree_row(bn, tn)
                self._refresh_table_tree_row(tn, bn)
        msg = '自动判罚完成：%d 处更新，%d 处跳过（无定约/无首引/PBN缺失）' % (len(changed), skipped)
        messagebox.showinfo('自动判罚首引', msg)
        self._refresh_grade()

    def _clear_all_lead_ok(self):
        changed = set()
        bad_hand_penalties_to_remove = []
        for bn in range(1, self.boards_count + 1):
            board_info = self.data['boards'].get(bn, {})
            table_rows = board_info.get('table_rows', {})
            for tn, row in table_rows.items():
                if row.get('skip'):
                    continue
                if row.get('lead_ok') is not None:
                    if row.get('lead_ok') == 'bad_hand':
                        bad_hand_penalties_to_remove.append(
                            '第%d桌第%d副首引牌张不在首攻人手中，NS-1 EW-1' % (tn, bn))
                    row['lead_ok'] = None
                    changed.add((bn, tn))
        if bad_hand_penalties_to_remove:
            penalties = self.data.setdefault('penalties', [])
            for pl in bad_hand_penalties_to_remove:
                if pl in penalties:
                    penalties.remove(pl)
        if changed:
            for bn, tn in changed:
                self._refresh_board_tree_row(bn, tn)
                self._refresh_table_tree_row(tn, bn)
        msg = '已清除 %d 处首引判罚结果' % len(changed)
        messagebox.showinfo('清除首引判罚', msg)
        self._refresh_grade()

    def _on_board_motion(self, event, board_num):
        sel_info = self._board_trees.get(board_num)
        if not sel_info:
            return
        tree = sel_info['tree']
        row_id = tree.identify_row(event.y)
        if not row_id:
            self._hide_row_tooltip()
            return
        tn = int(row_id)
        table_info = None
        for t in self.data['tables']:
            if t['table_num'] == tn:
                table_info = t
                break
        if table_info is None:
            table_info = {'north': '', 'south': '', 'east': '', 'west': ''}
        n = table_info.get('north', '') or ''
        s = table_info.get('south', '') or ''
        e = table_info.get('east', '') or ''
        w = table_info.get('west', '') or ''
        text = '桌%d  北: %s  南: %s  东: %s  西: %s' % (tn, n, s, e, w)
        self._show_row_tooltip(tree, event.x_root, event.y_root, text)

    def _on_table_motion(self, event, table_num):
        table_info = None
        for t in self.data['tables']:
            if t['table_num'] == table_num:
                table_info = t
                break
        if table_info is None:
            table_info = {'north': '', 'south': '', 'east': '', 'west': ''}
        n = table_info.get('north', '') or ''
        s = table_info.get('south', '') or ''
        e = table_info.get('east', '') or ''
        w = table_info.get('west', '') or ''
        text = '桌%d  北: %s  南: %s  东: %s  西: %s' % (table_num, n, s, e, w)
        tree = event.widget
        row_id = tree.identify_row(event.y)
        if not row_id:
            self._hide_row_tooltip()
            return
        self._show_row_tooltip(tree, event.x_root, event.y_root, text)

    def _show_row_tooltip(self, widget, x_root, y_root, text):
        if not hasattr(self, '_tooltip_win') or not self._tooltip_win or not self._tooltip_win.winfo_exists():
            self._tooltip_win = tw = tk.Toplevel(self)
            tw.wm_overrideredirect(True)
            tw.attributes('-topmost', True)
            tk.Label(tw, text=text, bg='#333', fg='white', font=('', 10),
                     padx=8, pady=4, relief='solid', borderwidth=1).pack()
        self._tooltip_win.deiconify()
        self._tooltip_win.config(bg='#333')
        for w in self._tooltip_win.winfo_children():
            w.config(text=text)
        self._tooltip_win.update_idletasks()
        self._tooltip_win.geometry('+%d+%d' % (x_root + 12, y_root + 18))

    def _hide_row_tooltip(self):
        if hasattr(self, '_tooltip_win') and self._tooltip_win and self._tooltip_win.winfo_exists():
            self._tooltip_win.withdraw()

    def _show_lead_ok_menu(self, tree, row_id, col_str, on_pick):
        try:
            cell_x, cell_y, cell_w, cell_h = tree.bbox(row_id, col_str)
        except Exception:
            return
        menu_x = tree.winfo_rootx() + cell_x
        menu_y = tree.winfo_rooty() + cell_y + cell_h

        popup = tk.Menu(self, tearoff=0)

        def pick(val):
            try:
                popup.destroy()
            except Exception:
                pass
            on_pick(val)

        popup.add_command(label='（未填）', command=lambda: pick(None))
        popup.add_command(label='✓ 正确', command=lambda: pick('ok'))
        popup.add_command(label='✗ 牌张错', command=lambda: pick('err'))
        popup.add_command(label='手外', command=lambda: pick('bad_hand'))
        popup.add_separator()
        popup.add_command(label='取消', command=lambda: popup.destroy())

        popup.tk_popup(menu_x, menu_y)

    BOARD_EDITABLE_COLS = {5: 'contract', 7: 'lead'}

    def _cancel_pending_lead_ok(self):
        if hasattr(self, '_pending_lead_ok_after') and self._pending_lead_ok_after:
            try:
                self.after_cancel(self._pending_lead_ok_after)
            except Exception:
                pass
            self._pending_lead_ok_after = None

    def _on_board_double_click(self, event, board_num):
        self._cancel_pending_lead_ok()
        sel_info = self._board_trees.get(board_num)
        if not sel_info:
            return
        tree = sel_info['tree']
        row_id = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not row_id or not col:
            return
        col_num = int(col.replace('#', ''))
        tn = int(row_id)
        field = self.BOARD_EDITABLE_COLS.get(col_num)
        if not field:
            return
        bbox = tree.bbox(row_id, col)
        if not bbox:
            return
        x, y, w, h = bbox
        cur_val = tree.set(row_id, col)
        entry = ttk.Entry(tree)
        entry.insert(0, cur_val)
        entry.select_range(0, 'end')
        entry.focus_set()
        entry.place(x=x, y=y, width=w, height=h)

        def commit(_e=None):
            new_val = entry.get().strip()
            entry.destroy()
            self._apply_board_cell_edit(board_num, tn, field, new_val)

        def cancel(_e=None):
            entry.destroy()

        entry.bind('<Return>', commit)
        entry.bind('<FocusOut>', commit)
        entry.bind('<Escape>', cancel)

    def _apply_board_cell_edit(self, board_num, table_num, field, value):
        row_data = self.data['boards'].setdefault(board_num, {}).setdefault('table_rows', {}).setdefault(table_num, {})
        old_score = row_data.get('actual_score', '')
        old_ci = row_data.get('contract_input', '')
        old_lead = row_data.get('lead', '')

        if field == 'score':
            try:
                row_data['actual_score'] = int(value) if value else ''
            except ValueError:
                row_data['actual_score'] = value
        elif field == 'contract':
            row_data['contract_input'] = value
            parsed = parse_result_string(value) if value else None
            if parsed:
                std_var = self.standard_input_vars.get(board_num)
                std_text = std_var.get().strip() if std_var else ''
                std_contracts = []
                for part in re.split(r'[,/;]', std_text):
                    part = part.strip().upper()
                    if part:
                        p = parse_result_string(part)
                        if p:
                            std_contracts.append(p['pure_contract'])
                row_data['contract_correct'] = 1 if parsed['pure_contract'] in std_contracts else 0
            else:
                row_data['contract_correct'] = ''
        elif field == 'lead':
            row_data['lead'] = value

        board_info = self.data['boards'].get(board_num, {})
        std_score = board_info.get('std_score')
        try:
            actual = float(row_data.get('actual_score') or 0)
        except (ValueError, TypeError):
            actual = None
        if actual is not None and std_score is not None:
            score_diff = actual - std_score
            row_data['score_diff'] = score_diff
            row_data['imp'] = calc_imp(score_diff)
        else:
            row_data['score_diff'] = ''
            row_data['imp'] = ''

        if value != (old_score if field == 'score' else (old_ci if field == 'contract' else old_lead)):
            self._auto_detect_bad_hand_single(board_num, table_num)

        self._refresh_board_tree_row(board_num, table_num)
        self._refresh_table_tree_row(table_num, board_num)
        self._refresh_grade()

    def _auto_detect_bad_hand_single(self, board_num, table_num):
        pbn_board = self.pbn_boards.get(board_num)
        if not pbn_board:
            return
        from .pbn_reader import is_lead_out_of_hand
        row_data = self.data['boards'].get(board_num, {}).get('table_rows', {}).get(table_num, {})
        if row_data.get('lead_ok') == 'bad_hand':
            return
        lead = row_data.get('lead', '') or ''
        ci = row_data.get('contract_input', '') or ''
        decl = ci[0] if ci and ci[0] in 'NESW' else ''
        if decl and lead and is_lead_out_of_hand(pbn_board, decl, lead):
            row_data['lead_ok'] = 'bad_hand'

    def _on_board_click_lead_ok(self, event, board_num):
        sel_info = self._board_trees.get(board_num)
        if not sel_info:
            return 'break'
        tree = sel_info['tree']
        row_id = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not row_id or not col:
            return 'break'
        col_num = int(col.replace('#', ''))
        if col_num != 9:
            return 'break'
        tn = int(row_id)

        def on_pick(lok):
            self.data['boards'].setdefault(board_num, {}).setdefault('table_rows', {}).setdefault(tn, {})['lead_ok'] = lok
            self._refresh_board_tree_row(board_num, tn)
            if tn in self._table_trees:
                self._refresh_table_tree_row(tn, board_num)
            self._refresh_grade()

        self._pending_lead_ok_after = self.after(250, lambda: self._show_lead_ok_menu(tree, row_id, col, on_pick))
        return 'break'

    def _on_table_click_lead_ok(self, event, table_num):
        tree = self._table_trees.get(table_num)
        if not tree:
            return 'break'
        row_id = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not row_id or not col:
            return 'break'
        col_num = int(col.replace('#', ''))
        if col_num != 8:
            return 'break'
        bn = int(row_id)

        def on_pick(lok):
            self.data['boards'].setdefault(bn, {}).setdefault('table_rows', {}).setdefault(table_num, {})['lead_ok'] = lok
            self._refresh_table_tree_row(table_num, bn)
            if bn in self._board_trees:
                self._refresh_board_tree_row(bn, table_num)
            self._refresh_grade()

        self._pending_lead_ok_after = self.after(250, lambda: self._show_lead_ok_menu(tree, row_id, col, on_pick))
        return 'break'

    def _refresh_board_tree_row(self, board_num, table_num):
        sel_info = self._board_trees.get(board_num)
        if not sel_info:
            return
        tree = sel_info['tree']
        row_data = self.data['boards'].get(board_num, {}).get('table_rows', {}).get(table_num, {})
        if row_data.get('skip'):
            return
        table_info = None
        for t in self.data['tables']:
            if t['table_num'] == table_num:
                table_info = t
                break
        lead_raw = row_data.get('lead', '') or ''
        ci = row_data.get('contract_input', '') or ''
        decl = ci[0] if ci and ci[0] in 'NESW' else ''
        lok = row_data.get('lead_ok')
        lok_text = {'ok': '✓', 'err': '✗', 'bad_hand': '手外'}.get(lok or '', '')
        display_lead = lead_raw
        extra_tags = []
        if lok == 'err' and lead_raw:
            lead_pos = lead_seat(decl) if decl else ''
            if lead_pos and table_info:
                lead_name = table_info.get(
                    {'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[lead_pos], '') or ''
                if lead_name:
                    display_lead = lead_raw + ' ' + lead_name
            extra_tags.append('lead_err')
        elif lok == 'bad_hand' and lead_raw:
            extra_tags.append('lead_bad')
        tag = 'odd' if (table_num - 1) % 2 == 1 else 'even'
        all_tags = (tag,) + tuple(extra_tags)
        north_name = table_info.get('north', '') if table_info else ''
        south_name = table_info.get('south', '') if table_info else ''
        players_str = 'N:%s S:%s' % (north_name or '?', south_name or '?')
        tree.item(str(table_num), values=(
            table_num,
            players_str,
            row_data.get('actual_score', '') or '',
            row_data.get('score_diff', '') or '',
            row_data.get('imp', '') or '',
            ci,
            row_data.get('contract_correct', '') or '',
            display_lead,
            lok_text,
        ), tags=all_tags)

    def _refresh_table_tree_row(self, table_num, board_num):
        tree = self._table_trees.get(table_num)
        if not tree:
            return
        row_data = self.data['boards'].get(board_num, {}).get('table_rows', {}).get(table_num, {})
        if row_data.get('skip'):
            return
        table_info = None
        for t in self.data['tables']:
            if t['table_num'] == table_num:
                table_info = t
                break
        lead_raw = row_data.get('lead', '') or ''
        ci = row_data.get('contract_input', '') or ''
        decl = ci[0] if ci and ci[0] in 'NESW' else ''
        lok = row_data.get('lead_ok')
        lok_text = {'ok': '✓', 'err': '✗', 'bad_hand': '手外'}.get(lok or '', '')
        display_lead = lead_raw
        extra_tags = []
        if lok == 'err' and lead_raw:
            lead_pos = lead_seat(decl) if decl else ''
            if lead_pos and table_info:
                lead_name = table_info.get(
                    {'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[lead_pos], '') or ''
                if lead_name:
                    display_lead = lead_raw + ' ' + lead_name
            extra_tags.append('lead_err')
        elif lok == 'bad_hand' and lead_raw:
            extra_tags.append('lead_bad')
        tag = 'odd' if (board_num - 1) % 2 == 1 else 'even'
        all_tags = (tag,) + tuple(extra_tags)
        tree.item(str(board_num), values=(
            board_num,
            declarer_by_board(board_num),
            row_data.get('actual_score', '') or '',
            ci,
            '',
            row_data.get('contract_correct', '') or '',
            display_lead,
            lok_text,
        ), tags=all_tags)

    def _build_ui(self):
        top = ttk.Frame(self, padding=8)
        top.pack(fill='x')
        ttk.Label(top, text='比赛 %d' % self.match_number, font=('', 14, 'bold')).pack(side='left')
        self.count_labels = {}
        lbl_b = ttk.Label(top, text='牌数: %d' % self.boards_count)
        lbl_b.pack(side='left', padx=15)
        lbl_t = ttk.Label(top, text='桌数: %d' % self.tables_count)
        lbl_t.pack(side='left')
        self.count_labels['boards'] = lbl_b
        self.count_labels['tables'] = lbl_t
        ttk.Button(top, text='生成牌型表', command=self._gen_board_table).pack(side='left', padx=5)
        ttk.Button(top, text='保存并同步汇总', command=self._save_and_sync).pack(side='right', padx=5)
        ttk.Button(top, text='保存', command=self._save).pack(side='right', padx=5)
        ttk.Button(top, text='取消', command=self.destroy).pack(side='right', padx=5)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill='both', expand=True, padx=8, pady=5)

        self._build_standard_tab()
        self._build_tables_tab()

        self.board_notebook = ttk.Notebook(self.notebook)
        self.notebook.add(self.board_notebook, text='牌视角')

        self.table_notebook = ttk.Notebook(self.notebook)
        self.notebook.add(self.table_notebook, text='桌视角')

        self._table_trees = {}
        self._board_tabs = {}
        self._board_trees = {}

        for bn in range(1, self.boards_count + 1):
            self._build_board_first_tab(bn)
        for t in range(1, self.tables_count + 1):
            self._build_table_tab(t)

        self._build_grade_tab()

    def _build_standard_tab(self):
        frame = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(frame, text='标准结果')

        tip = ttk.Label(frame, text='每副牌录入一个或多个标准定约/结果（用逗号分隔多个），如: N4H+2 或 N4H+2, E4S=', foreground='gray')
        tip.pack(anchor='w', pady=(0, 5))

        cols = ('board', 'declarer', 'input', 'pure_contract', 'score')
        tree_frame = ttk.Frame(frame)
        tree_frame.pack(fill='both', expand=True)

        tree = ttk.Treeview(tree_frame, columns=cols, show='headings', height=20)
        tree.heading('board', text='牌号')
        tree.heading('declarer', text='默认庄家')
        tree.heading('input', text='标准结果录入')
        tree.heading('pure_contract', text='标准定约(纯)')
        tree.heading('score', text='标准分')
        tree.column('board', width=60, anchor='center')
        tree.column('declarer', width=80, anchor='center')
        tree.column('input', width=250)
        tree.column('pure_contract', width=200, anchor='center')
        tree.column('score', width=100, anchor='center')
        tree.tag_configure('odd', background='#f5f5f5')
        tree.pack(side='left', fill='both', expand=True)

        scroll = ttk.Scrollbar(tree_frame, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')

        self.standard_tree = tree
        self.standard_input_vars = {}
        self._standard_items = {}

        tree.bind('<Double-1>', lambda e: self._on_standard_double_click(e))

        for i in range(1, self.boards_count + 1):
            default_declarer = declarer_by_board(i)
            board_data = self.data['boards'].get(i, {})
            inferred_input = board_data.get('std_contract_full', '') or board_data.get('std_contract_raw', '')

            input_var = tk.StringVar(value=str(inferred_input) if inferred_input else '')
            self.standard_input_vars[i] = input_var

            row_idx = i - 1
            tag = 'odd' if row_idx % 2 == 1 else 'even'
            item = tree.insert('', 'end', iid=str(i), values=(
                i,
                default_declarer,
                '',
                '',
                ''
            ), tags=(tag,))

            input_var.trace_add('write', lambda *a, b=i: self._on_standard_input(b))
            tree.set(item, 'input', str(inferred_input) if inferred_input else '')
            self._standard_items[i] = item

            self._update_standard_row(i)

        btn_row = ttk.Frame(frame)
        btn_row.pack(fill='x', pady=10)
        ttk.Button(btn_row, text='批量填充', command=self._batch_fill_standard).pack(side='left', padx=5)
        ttk.Separator(btn_row, orient='vertical').pack(side='left', fill='y', padx=10)

        ttk.Label(btn_row, text='添加:').pack(side='left')
        self.add_boards_var = tk.StringVar(value='12')
        ttk.Entry(btn_row, textvariable=self.add_boards_var, width=5).pack(side='left', padx=3)
        ttk.Button(btn_row, text='副牌', command=self._add_boards).pack(side='left', padx=3)
        ttk.Button(btn_row, text='删除选中行', command=self._delete_selected_boards).pack(side='left', padx=10)

    def _on_standard_input(self, board_num):
        self._update_standard_row(board_num)

    def _update_standard_row(self, board_num):
        var = self.standard_input_vars.get(board_num)
        if not var:
            return
        text = var.get().strip()
        item = self._standard_items.get(board_num)
        if not item:
            return

        board_data = self.data['boards'].get(board_num, {})
        inferred_full = board_data.get('std_contract_full', '')
        inferred_score = board_data.get('std_score', '')

        if not text:
            if inferred_full:
                self.standard_tree.set(item, 'pure_contract', inferred_full)
            else:
                self.standard_tree.set(item, 'pure_contract', '')
            if inferred_score != '' and inferred_score is not None:
                self.standard_tree.set(item, 'score', str(inferred_score))
            else:
                self.standard_tree.set(item, 'score', '')
            return

        contracts = []
        scores = []
        for part in re.split(r'[,/;]', text):
            part = part.strip().upper()
            if not part:
                continue
            parsed = parse_result_string(part)
            if parsed:
                contracts.append(parsed['pure_contract'])
                sign = parsed['sign']
                tricks = parsed['tricks']
                if sign == '+':
                    trick_diff = tricks
                elif sign == '=':
                    trick_diff = 0
                else:
                    trick_diff = -tricks
                score = calc_score(parsed['level'], parsed['suit'], trick_diff)
                if parsed['declarer'] in ('E', 'W'):
                    score = -score
                scores.append(str(score) if score is not None else '?')

        self.standard_tree.set(item, 'pure_contract', ', '.join(contracts))
        self.standard_tree.set(item, 'score', ', '.join(scores))

    def _on_standard_double_click(self, event):
        tree = self.standard_tree
        row_id = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not row_id or not col:
            return
        col_num = int(col.replace('#', ''))
        if col_num != 3:
            return
        bn = int(row_id)
        bbox = tree.bbox(row_id, col)
        if not bbox:
            return
        x, y, w, h = bbox
        var = self.standard_input_vars.get(bn)
        cur_val = var.get() if var else tree.set(row_id, col)
        entry = ttk.Entry(tree)
        entry.insert(0, cur_val)
        entry.select_range(0, 'end')
        entry.focus_set()
        entry.place(x=x, y=y, width=w, height=h)

        def commit(_e=None):
            new_val = entry.get().strip()
            entry.destroy()
            if var:
                var.set(new_val)
            tree.set(row_id, col, new_val)

        def cancel(_e=None):
            entry.destroy()

        entry.bind('<Return>', commit)
        entry.bind('<FocusOut>', commit)
        entry.bind('<Escape>', cancel)

    def _batch_fill_standard(self):
        dlg = BatchStandardDialog(self)
        self.wait_window(dlg)
        if dlg.results:
            for board_num, text in dlg.results.items():
                if 1 <= board_num <= self.boards_count:
                    self.standard_input_vars[board_num].set(text)

    def _refresh_count_labels(self):
        self.count_labels['boards'].config(text='牌数: %d' % self.boards_count)
        self.count_labels['tables'].config(text='桌数: %d' % self.tables_count)

    def _add_boards(self):
        try:
            n = int(self.add_boards_var.get().strip())
        except ValueError:
            messagebox.showerror('错误', '请输入正整数')
            return
        if n <= 0:
            messagebox.showerror('错误', '请输入正整数')
            return

        start = self.boards_count + 1
        for i in range(start, start + n):
            default_declarer = declarer_by_board(i)
            input_var = tk.StringVar(value='')
            self.standard_input_vars[i] = input_var

            row_idx = i - 1
            tag = 'odd' if row_idx % 2 == 1 else 'even'
            item = self.standard_tree.insert('', 'end', iid=str(i), values=(
                i, default_declarer, '', '', '',
            ), tags=(tag,))
            self._standard_items[i] = item

            input_var.trace_add('write', lambda *a, b=i: self._on_standard_input(b))

            for tn in range(1, self.tables_count + 1):
                ttree = self._table_trees.get(tn)
                if ttree is not None:
                    ttree.insert('', 'end', iid=str(i), values=(
                        i, default_declarer, '', '', '', '', '', ''
                    ), tags=(tag,))

            self._build_board_first_tab(i)

        self.boards_count += n
        self._refresh_count_labels()

    def _delete_selected_boards(self):
        sel = self.standard_tree.selection()
        if not sel:
            messagebox.showinfo('提示', '请先选中要删除的行')
            return

        nums_to_del = sorted([int(iid) for iid in sel], reverse=True)
        for bn in nums_to_del:
            self.standard_tree.delete(str(bn))
            self._standard_items.pop(bn, None)
            self.standard_input_vars.pop(bn, None)
            for tn in range(1, self.tables_count + 1):
                ttree = self._table_trees.get(tn)
                if ttree is not None:
                    try:
                        ttree.delete(str(bn))
                    except Exception:
                        pass
            for i in range(self.board_notebook.index('end') - 1, -1, -1):
                if self.board_notebook.tab(i, 'text') == '牌%d' % bn:
                    self.board_notebook.forget(i)
                    break
            self._board_trees.pop(bn, None)

        self.boards_count -= len(nums_to_del)
        self._renumber_boards()
        self._refresh_count_labels()

    def _renumber_boards(self):
        rows = []
        for old_bn in sorted(self._standard_items.keys()):
            item = self._standard_items[old_bn]
            vals = list(self.standard_tree.item(item, 'values'))
            text = self.standard_input_vars.get(old_bn, tk.StringVar()).get()
            rows.append((vals, text))

        for item_iid in self.standard_tree.get_children():
            self.standard_tree.delete(item_iid)

        self._standard_items = {}
        self.standard_input_vars = {}

        for idx, (vals, text) in enumerate(rows):
            new_bn = idx + 1
            new_declarer = declarer_by_board(new_bn)
            tag = 'odd' if idx % 2 == 1 else 'even'
            item = self.standard_tree.insert('', 'end', iid=str(new_bn), values=(
                new_bn, new_declarer, vals[2], vals[3], vals[4]
            ), tags=(tag,))
            self._standard_items[new_bn] = item
            var = tk.StringVar(value=text)
            self.standard_input_vars[new_bn] = var
            var.trace_add('write', lambda *a, b=new_bn: self._on_standard_input(b))
            self._update_standard_row(new_bn)

        for tn in range(1, self.tables_count + 1):
            ttree = self._table_trees.get(tn)
            if ttree is None:
                continue
            t_rows = []
            for old_bn_str in ttree.get_children():
                old_bn = int(old_bn_str)
                t_rows.append((old_bn, list(ttree.item(old_bn_str, 'values'))))
            t_rows.sort(key=lambda x: x[0])

            for old_bn_str in ttree.get_children():
                ttree.delete(old_bn_str)

            self._table_trees[tn] = ttree
            for idx, (old_bn, vals) in enumerate(t_rows):
                new_bn = idx + 1
                new_declarer = declarer_by_board(new_bn)
                tag = 'odd' if idx % 2 == 1 else 'even'
                ttree.insert('', 'end', iid=str(new_bn), values=(
                    new_bn, new_declarer, vals[2], vals[3], vals[4], vals[5], vals[6], vals[7]
                ), tags=(tag,))

        for old_bn in list(self._board_trees):
            self._board_trees.pop(old_bn, None)

        for i in range(self.board_notebook.index('end') - 1, -1, -1):
            self.board_notebook.forget(i)

        for new_bn in range(1, self.boards_count + 1):
            self._build_board_first_tab(new_bn)

    def _build_board_first_tab(self, board_num):

        frame = ttk.Frame(self.board_notebook, padding=6)
        self.board_notebook.add(frame, text='牌%d' % board_num)

        pbn_info = self.pbn_boards.get(board_num, None)

        board_frame = ttk.LabelFrame(frame, text='第 %d 副牌  -  ★=庄家  ●=首攻  ◇=明手' % board_num, padding=6)
        board_frame.pack(fill='x', pady=(0, 6))

        dealer_text = ''
        actual_declarer = declarer_by_board(board_num)

        if pbn_info:
            dealer_text = '发牌人 %s' % pbn_info['dealer']
            try:
                s = self.standard_input_vars.get(board_num, tk.StringVar()).get()
                parsed = parse_result_string(s) if s else None
                if parsed:
                    actual_declarer = parsed['declarer']
            except Exception:
                pass
            leader = lead_seat(actual_declarer)
            dummy = PARTNER[actual_declarer]
            dealer_pbn = pbn_info['dealer']

            board_data = self.data['boards'].get(board_num, {})
            std_display = board_data.get('std_contract_full', '') or board_data.get('std_contract_raw', '') or '-'
            std_score_text = board_data.get('std_score', '')
            std_score_text = std_score_text if std_score_text != '' else '-'
            info_bar = ttk.Label(board_frame, text='%s   庄家 %s   明手 %s   首攻 %s    |    标准结果: %s   标准分: %s' % (
                dealer_text, actual_declarer, dummy, leader, std_display, std_score_text
            ), font=('', 14, 'bold'), foreground='#222')
            info_bar.pack(anchor='w', pady=(0, 4))

            canvas_w, canvas_h = 720, 360
            canvas = tk.Canvas(board_frame, width=canvas_w, height=canvas_h,
                               bg='#fafafa', highlightthickness=1, highlightbackground='#ccc')
            canvas.pack()

            hands = pbn_info['deal']['hands']

            font_seat = ('Arial', 12, 'bold')
            font_marker = ('Arial', 10, 'bold')
            font_suit = ('Arial', 16, 'bold')
            font_cards = ('Consolas', 15, 'bold')
            line_gap = 22
            suit_order = [('S', '♠'), ('H', '♥'), ('D', '♦'), ('C', '♣')]

            def draw_one_seat(seat_code, x_label_left, cy_top, is_declarer, is_leader, is_dummy, is_dealer, rtl=False):
                seat_name = {'N': '北', 'S': '南', 'E': '东', 'W': '西'}[seat_code]
                label_color = '#333'
                marker_text = ''
                marker_color = '#999'
                if is_declarer:
                    marker_text = ' ★庄'
                    marker_color = '#c00'
                    label_color = '#c00'
                elif is_leader:
                    marker_text = ' ●首'
                    marker_color = '#06c'
                    label_color = '#06c'
                elif is_dummy:
                    marker_text = ' ◇明'
                    marker_color = '#888'
                elif is_dealer:
                    marker_text = ' (发)'
                    marker_color = '#aaa'

                label_text = seat_name + marker_text
                anchor = 'e' if rtl else 'w'
                label_x = x_label_left - 80 if rtl else x_label_left

                canvas.create_text(label_x, cy_top, text=label_text,
                                   font=font_seat, fill=label_color, anchor=anchor)

                hand = hands[seat_code]
                suit_char_w = 14
                gap = 22
                for i, (suit_code, suit_char) in enumerate(suit_order):
                    y = cy_top + 17 + i * line_gap
                    is_red = suit_code in ('H', 'D')
                    suit_color = '#d40000' if is_red else '#222'
                    cards = hand.get(suit_code, '') or '-'
                    if rtl:
                        suit_x = x_label_left
                        cards_x = x_label_left - suit_char_w - gap
                        canvas.create_text(suit_x, y, text=suit_char,
                                           font=font_suit, fill=suit_color, anchor='e')
                        canvas.create_text(cards_x, y, text=cards,
                                           font=font_cards, fill='#111', anchor='e')
                    else:
                        suit_x = x_label_left
                        cards_x = x_label_left + suit_char_w + gap
                        canvas.create_text(suit_x, y, text=suit_char,
                                           font=font_suit, fill=suit_color, anchor='w')
                        canvas.create_text(cards_x, y, text=cards,
                                           font=font_cards, fill='#111', anchor='w')

            x_w = 50
            x_ns = 230
            x_e = 420
            cy_n = 18
            cy_we = cy_n + 4 * line_gap + 18
            cy_s = cy_we + 4 * line_gap + 18

            draw_one_seat('N', x_ns, cy_n,
                          'N' == actual_declarer, 'N' == leader,
                          'N' == dummy, 'N' == dealer_pbn)
            draw_one_seat('S', x_ns, cy_s,
                          'S' == actual_declarer, 'S' == leader,
                          'S' == dummy, 'S' == dealer_pbn)
            draw_one_seat('W', x_w, cy_we,
                          'W' == actual_declarer, 'W' == leader,
                          'W' == dummy, 'W' == dealer_pbn)
            draw_one_seat('E', x_e, cy_we,
                          'E' == actual_declarer, 'E' == leader,
                          'E' == dummy, 'E' == dealer_pbn)
        else:
            board_data = self.data['boards'].get(board_num, {})
            std_display = board_data.get('std_contract_full', '') or board_data.get('std_contract_raw', '') or '-'
            std_score_text = board_data.get('std_score', '')
            std_score_text = std_score_text if std_score_text != '' else '-'
            ttk.Label(board_frame, text='（未找到第 %d 副牌的 pbn 数据）  标准结果: %s   标准分: %s' % (
                board_num, std_display, std_score_text
            ), foreground='#888', font=('', 14)).pack()

        result_frame = ttk.LabelFrame(frame, text='各桌成绩（横向视角） - 双击行编辑', padding=6)
        result_frame.pack(fill='both', expand=True)

        cols = ('table', 'players', 'score', 'diff', 'imp', 'contract', 'correct', 'lead', 'lead_ok')
        tree = ttk.Treeview(result_frame, columns=cols, show='headings', height=20)
        headings = [('table', '桌号', 55), ('players', '牌手', 110),
                    ('score', '实际分(NS)', 90), ('diff', '分差', 60), ('imp', 'IMP', 60),
                    ('contract', '定约', 100),
                    ('correct', '定约正确', 70), ('lead', '首攻', 65), ('lead_ok', '首攻对?', 75)]
        for c, t, w in headings:
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor='center')
        tree.tag_configure('odd', background='#f5f5f5')
        tree.tag_configure('even', background='#ffffff')
        vsb = ttk.Scrollbar(result_frame, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side='left', fill='both', expand=True)
        vsb.pack(side='right', fill='y')

        board_std_raw = self.data['boards'].get(board_num, {}).get('std_contract_raw', '')
        board_std_score = self.data['boards'].get(board_num, {}).get('std_score', '')

        for tn in range(1, self.tables_count + 1):
            table_info = None
            for t in self.data['tables']:
                if t['table_num'] == tn:
                    table_info = t
                    break
            north_name = table_info.get('north', '') if table_info else ''
            south_name = table_info.get('south', '') if table_info else ''
            east_name = table_info.get('east', '') if table_info else ''
            west_name = table_info.get('west', '') if table_info else ''
            players_str = 'N:%s S:%s' % (north_name or '?', south_name or '?')

            row_data = self.data['boards'].get(board_num, {}).get('table_rows', {}).get(tn, {})
            if row_data.get('skip'):
                continue

            ci = row_data.get('contract_input', '') or ''
            decl = ci[0] if ci and ci[0] in 'NESW' else ''
            lok = row_data.get('lead_ok')
            lok_text = {'ok': '✓', 'err': '✗', 'bad_hand': '手外'}.get(lok or '', '')
            lead_raw = row_data.get('lead', '') or ''

            display_lead = lead_raw
            extra_tags = []
            if lok == 'err' and lead_raw:
                lead_pos = lead_seat(decl) if decl else ''
                if lead_pos and table_info:
                    lead_name = table_info.get(
                        {'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[lead_pos], '') or ''
                    if lead_name:
                        display_lead = lead_raw + ' ' + lead_name
                extra_tags.append('lead_err')
            elif lok == 'bad_hand' and lead_raw:
                extra_tags.append('lead_bad')

            tag = 'odd' if (tn - 1) % 2 == 1 else 'even'
            all_tags = (tag,) + tuple(extra_tags)
            tree.insert('', 'end', iid=str(tn), values=(
                tn,
                players_str,
                row_data.get('actual_score', '') or '',
                row_data.get('score_diff', '') or '',
                row_data.get('imp', '') or '',
                ci,
                row_data.get('contract_correct', '') or '',
                display_lead,
                lok_text,
            ), tags=all_tags)

        tree.bind('<Double-1>', lambda e, bn=board_num: self._on_board_double_click(e, bn))
        tree.bind('<ButtonRelease-1>', lambda e, bn=board_num: self._on_board_click_lead_ok(e, bn))
        tree.bind('<Motion>', lambda e, bn=board_num: self._on_board_motion(e, bn))
        tree.bind('<Leave>', lambda e: self._hide_row_tooltip())

        tab_idx = self.board_notebook.index('end') - 1
        self._board_trees[board_num] = {'index': tab_idx, 'tree': tree}

    def _add_tables(self):
        try:
            n = int(self.add_tables_var.get().strip())
        except ValueError:
            messagebox.showerror('错误', '请输入正整数')
            return
        if n <= 0:
            messagebox.showerror('错误', '请输入正整数')
            return

        start = self.tables_count + 1
        for tn in range(start, start + n):
            self._build_table_tab(tn)
            self.data['tables'].append({
                'table_num': tn,
                'north': '', 'south': '', 'east': '', 'west': '',
                'ns_adj': 0, 'ew_adj': 0,
                'completed': 0, 'settle_boards': 4,
            })

            tag = 'odd' if (tn - 1) % 2 == 1 else 'even'
            self.tables_tree.insert('', 'end', iid=str(tn),
                                    values=(tn, '', '', '', '', '', ''),
                                    tags=(tag,))

            for bn in range(1, self.boards_count + 1):
                tab_info = self._board_trees.get(bn)
                if tab_info:
                    t = tab_info['tree']
                    t.insert('', 'end', iid=str(tn), values=(
                        tn, '', '', '', '', '', '', '', '', '', ''
                    ), tags=(tag,))

        self.tables_count += n
        self._refresh_count_labels()

    def _delete_selected_tables(self):
        sel = self.tables_tree.selection()
        if not sel:
            messagebox.showinfo('提示', '请先选中要删除的桌')
            return

        nums_to_del = sorted([int(iid) for iid in sel], reverse=True)
        for tn in nums_to_del:
            self.tables_tree.delete(str(tn))
            self._table_trees.pop(tn, None)
            try:
                tab_idx = None
                for i in range(self.table_notebook.index('end')):
                    if self.table_notebook.tab(i, 'text') == '桌%d' % tn:
                        tab_idx = i
                        break
                if tab_idx is not None:
                    self.table_notebook.forget(tab_idx)
            except Exception:
                pass

            for bn in range(1, self.boards_count + 1):
                tab_info = self._board_trees.get(bn)
                if tab_info:
                    try:
                        tab_info['tree'].delete(str(tn))
                    except Exception:
                        pass

            self.data['tables'] = [t for t in self.data['tables'] if t['table_num'] != tn]

        self.tables_count -= len(nums_to_del)
        self._renumber_tables()
        self._refresh_count_labels()

    SEATING_DEFAULT_LAYOUTS = {
        4:  [[2, 1], [3, 4]],
        6:  [[3, 2, 1], [4, 5, 6]],
        9:  [[3, 2, 1], [4, 9, 8], [5, 6, 7]],
        12: [[6, 5, 4, 3, 2, 1], [7, 8, 9, 10, 11, 12]],
        15: [[5, 4, 3, 2, 1], [6, 10, 9, 8, 7], [11, 12, 13, 14, 15]],
    }

    def _make_default_template(self, n):
        return self.SEATING_DEFAULT_LAYOUTS.get(n) or self._build_default_layout(n)

    def _build_default_layout(self, n):
        import math
        cols = math.ceil(math.sqrt(n * 2))
        rows = math.ceil(n / cols)
        grid = []
        for r in range(rows):
            row_nums = list(range(r * cols + 1, min((r + 1) * cols, n) + 1))
            grid.append(row_nums)
        return grid

    def _save_template_grid(self, grid, path, n):
        import openpyxl as _oxl
        from openpyxl.styles import Alignment, Font
        wb = _oxl.Workbook()
        ws = wb.active
        ws.title = '座位表模板'
        for r_idx, row in enumerate(grid, 1):
            for c_idx, val in enumerate(row, 1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.font = Font(size=26)
            ws.row_dimensions[r_idx].height = 33
        for c_idx in range(1, max(len(r) for r in grid) + 1):
            ws.column_dimensions[_oxl.utils.get_column_letter(c_idx)].width = 15
        wb.save(path)

    def _gen_seating_chart(self):
        import os as _os
        from openpyxl import load_workbook

        template_paths = [
            _os.path.join(self.project_dir, '座位表模板.xlsx'),
            r'C:\新睿\example\座位表模板.xlsx',
        ]
        tpl_path = None
        for p in template_paths:
            if _os.path.isfile(p):
                tpl_path = p
                break

        if tpl_path is None:
            prompt = ('未找到座位表模板。\n\n'
                      '当前比赛共 %d 桌，请输入模板所需桌数\n'
                      '(留空直接用 %d 桌默认布局)：') % (self.tables_count, self.tables_count)
            import tkinter.simpledialog as _sd
            user_n = _sd.askinteger('生成模板', prompt, initialvalue=self.tables_count,
                                    minvalue=1, maxvalue=50)
            if user_n is None:
                return

            candidate_sizes = sorted(k for k in self.SEATING_DEFAULT_LAYOUTS if k >= user_n)
            chosen = candidate_sizes[0] if candidate_sizes else user_n

            template_grid = self._make_default_template(chosen)
            tpl_path = _os.path.join(self.project_dir, '座位表模板.xlsx')
            self._save_template_grid(template_grid, tpl_path, chosen)
            _os.startfile(tpl_path)
        else:
            tpl_wb = load_workbook(tpl_path)
            tpl_ws = tpl_wb.active

            template_grid = []
            for row in tpl_ws.iter_rows(values_only=True):
                row_nums = []
                for val in row:
                    try:
                        row_nums.append(int(val))
                    except (ValueError, TypeError):
                        row_nums.append(None)
                template_grid.append(row_nums)
            tpl_wb.close()

        if not template_grid or not any(template_grid[0]):
            messagebox.showerror('模板错误', '座位表模板中没有桌号数据')
            return

        max_col_tpl = max(len(r) for r in template_grid)
        for r in template_grid:
            while len(r) < max_col_tpl:
                r.append(None)

        seating_wb = openpyxl.Workbook()
        seating_ws = seating_wb.active
        seating_ws.title = '座位表'

        pos_to_key = {'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}
        for tr, row in enumerate(template_grid):
            for tc, table_num in enumerate(row):
                if table_num is None:
                    continue
                table_info = None
                for t in self.data.get('tables', []):
                    if t['table_num'] == table_num:
                        table_info = t
                        break
                if table_info is None:
                    continue

                base_r = 2 * tr + 1
                base_c = 2 * tc + 1
                cell_map = {
                    (base_r, base_c):     'W',
                    (base_r, base_c + 1): 'N',
                    (base_r + 1, base_c): 'S',
                    (base_r + 1, base_c + 1): 'E',
                }
                for (rr, cc), pos in cell_map.items():
                    name = (table_info.get(pos_to_key[pos]) or '').strip()
                    seating_ws.cell(row=rr, column=cc, value=name)

        max_r = 2 * len(template_grid)
        max_c = 2 * max_col_tpl
        for rr in range(1, max_r + 1):
            for cc in range(1, max_c + 1):
                cell = seating_ws.cell(row=rr, column=cc)
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.font = Font(size=26)
                cell.border = openpyxl.styles.Border(
                    left=openpyxl.styles.Side(style='thin'),
                    right=openpyxl.styles.Side(style='thin'),
                    top=openpyxl.styles.Side(style='thin'),
                    bottom=openpyxl.styles.Side(style='thin'),
                )
        for rr in range(1, max_r + 1):
            seating_ws.row_dimensions[rr].height = 33
        for cc in range(1, max_c + 1):
            seating_ws.column_dimensions[openpyxl.utils.get_column_letter(cc)].width = 15

        out_dir = _os.path.join(self.project_dir, '座位表')
        _os.makedirs(out_dir, exist_ok=True)
        out_path = _os.path.join(out_dir, '%d座位表.xlsx' % self.match_number)
        seating_wb.save(out_path)
        seating_wb.close()

        messagebox.showinfo('生成成功',
                            '座位表已生成：\n%s\n\n桌数: %d（模板中 %d 个位置已填充）' % (
                                out_path,
                                self.tables_count,
                                sum(1 for r in template_grid for v in r if v is not None),
                            ))

    def _renumber_tables(self):
        row_list = []
        for item_iid in self.tables_tree.get_children():
            vals = list(self.tables_tree.item(item_iid, 'values'))
            row_list.append(vals)

        for item_iid in self.tables_tree.get_children():
            self.tables_tree.delete(item_iid)

        new_table_trees = {}
        for idx, vals in enumerate(row_list):
            new_tn = idx + 1
            tag = 'odd' if idx % 2 == 1 else 'even'
            self.tables_tree.insert('', 'end', iid=str(new_tn),
                                    values=(new_tn, vals[1], vals[2], vals[3], vals[4], vals[5], vals[6]),
                                    tags=(tag,))

            old_tn = int(vals[0])
            if old_tn in self._table_trees:
                old_tree = self._table_trees.pop(old_tn)
                self._renumber_table_tab(old_tree, old_tn, new_tn)
                new_table_trees[new_tn] = old_tree

        self._table_trees.update(new_table_trees)

        for bn in range(1, self.boards_count + 1):
            tab_info = self._board_trees.get(bn)
            if not tab_info:
                continue
            t = tab_info['tree']
            t_rows = []
            for old_tn_str in t.get_children():
                old_tn = int(old_tn_str)
                t_rows.append((old_tn, list(t.item(old_tn_str, 'values'))))
            t_rows.sort(key=lambda x: x[0])
            for old_tn_str in t.get_children():
                t.delete(old_tn_str)
            for idx, (old_tn, vals) in enumerate(t_rows):
                new_tn = idx + 1
                tag = 'odd' if idx % 2 == 1 else 'even'
                t.insert('', 'end', iid=str(new_tn), values=(new_tn,) + tuple(vals[1:]), tags=(tag,))

    def _renumber_table_tab(self, tree, old_tn, new_tn):
        for i in range(self.table_notebook.index('end')):
            if self.table_notebook.tab(i, 'text') == '桌%d' % old_tn:
                self.table_notebook.tab(i, text='桌%d' % new_tn)
                break

        rows = []
        for bn_str in tree.get_children():
            vals = list(tree.item(bn_str, 'values'))
            rows.append((int(bn_str), vals))
        rows.sort(key=lambda x: x[0])

        for bn_str in tree.get_children():
            tree.delete(bn_str)

        for idx, (old_bn, vals) in enumerate(rows):
            tag = 'odd' if idx % 2 == 1 else 'even'
            tree.insert('', 'end', iid=str(old_bn), values=vals, tags=(tag,))

    def _build_tables_tab(self):
        frame = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(frame, text='桌名单')

        top = ttk.Frame(frame)
        top.pack(fill='x', pady=(0, 10))
        ttk.Label(top, text='提示：点击每个桌号编辑4个座位的学生。三人桌请留空明手位置。', foreground='gray').pack(side='left')

        cols = ('table', 'N', 'S', 'E', 'W', '3人桌', '起始牌')
        tree_frame = ttk.Frame(frame)
        tree_frame.pack(fill='both', expand=True)

        tree = ttk.Treeview(tree_frame, columns=cols, show='headings', height=20)
        for c, t, w, a in [
            ('table', '桌号', 60, 'center'),
            ('N', '北', 120, 'center'), ('S', '南', 120, 'center'),
            ('E', '东', 120, 'center'), ('W', '西', 120, 'center'),
            ('3人桌', '3人桌', 70, 'center'),
            ('起始牌', '起始牌号', 80, 'center'),
        ]:
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor=a)
        tree.tag_configure('odd', background='#f5f5f5')
        tree.pack(side='left', fill='both', expand=True)

        self.tables_tree = tree

        all_students = self._get_student_names()

        for i in range(1, self.tables_count + 1):
            existing = None
            for t in self.data['tables']:
                if t['table_num'] == i:
                    existing = t
                    break
            if existing:
                n = existing.get('north', '') or ''
                s = existing.get('south', '') or ''
                e = existing.get('east', '') or ''
                w = existing.get('west', '') or ''
                three = existing.get('three_person', False) or False
            else:
                n = s = e = w = ''
                three = False

            n, s, e, w = self._annotate_for_inactive_pair(n, s, e, w, three)

            three_text = '是' if three else ''

            tag = 'odd' if (i - 1) % 2 == 1 else 'even'
            tree.insert('', 'end', iid=str(i),
                        values=(i, n, s, e, w, three_text, ''),
                        tags=(tag,))

        tree.bind('<Double-1>', lambda e: self._edit_table())

        edit_btn_frame = ttk.Frame(frame)
        edit_btn_frame.pack(fill='x', pady=10)
        ttk.Button(edit_btn_frame, text='编辑选中桌', command=self._edit_table).pack(side='left', padx=5)
        ttk.Separator(edit_btn_frame, orient='vertical').pack(side='left', fill='y', padx=10)

        ttk.Label(edit_btn_frame, text='添加:').pack(side='left')
        self.add_tables_var = tk.StringVar(value='6')
        ttk.Entry(edit_btn_frame, textvariable=self.add_tables_var, width=5).pack(side='left', padx=3)
        ttk.Button(edit_btn_frame, text='桌', command=self._add_tables).pack(side='left', padx=3)
        ttk.Button(edit_btn_frame, text='删除选中桌', command=self._delete_selected_tables).pack(side='left', padx=10)
        ttk.Separator(edit_btn_frame, orient='vertical').pack(side='left', fill='y', padx=10)
        ttk.Button(edit_btn_frame, text='自动填写座位', command=self._auto_fill_seating).pack(side='left', padx=5)
        ttk.Button(edit_btn_frame, text='生成座位表Excel', command=self._gen_seating_chart).pack(side='left', padx=5)

    def _auto_fill_seating(self):
        pairs = self._load_pairs_for_dialog()
        dlg = SeatingAutoDialog(self, pairs, self.tables_count, self._get_student_names())
        self.wait_window(dlg)
        if not dlg.result:
            return
        pairs_final = dlg.result
        tables_needed = (len(pairs_final) + 1) // 2
        if tables_needed > self.tables_count:
            if not messagebox.askyesno('桌数不足',
                    f'当前有 {self.tables_count} 桌，但需要 {tables_needed} 桌来安排 {len(pairs_final)} 个搭档对。\n是否自动添加 {tables_needed - self.tables_count} 桌？'):
                return
            self._ensure_table_count(tables_needed)
        self._apply_snake_seating(pairs_final)
        self._refresh_tables_tree_and_boards()

    def _load_pairs_for_dialog(self):
        from .project import get_score_summary_path
        import os as _os
        path = get_score_summary_path(self.project_dir)
        if not _os.path.exists(path):
            return []
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            if '课堂打牌' not in wb.sheetnames:
                wb.close()
                return []
            ws = wb['课堂打牌']
            pairs = []
            for r in ws.iter_rows(min_row=2, values_only=True):
                rank, p1, p2, avg = r[0], r[1], r[2], r[3]
                if not p1 or not p2 or avg is None or avg == '':
                    continue
                try:
                    avg_val = round(float(avg), 2)
                except (ValueError, TypeError):
                    avg_val = 0.0
                pairs.append({'p1': str(p1).strip(), 'p2': str(p2).strip(), 'avg': avg_val})
            pairs.sort(key=lambda x: -x['avg'])
            wb.close()
            return pairs
        except Exception:
            return []

    def _ensure_table_count(self, target):
        while self.tables_count < target:
            tn = self.tables_count + 1
            self._build_table_tab(tn)
            self.data['tables'].append({
                'table_num': tn,
                'north': '', 'south': '', 'east': '', 'west': '',
                'ns_adj': 0, 'ew_adj': 0,
                'completed': 0, 'settle_boards': 4,
            })
            tag = 'odd' if (tn - 1) % 2 == 1 else 'even'
            self.tables_tree.insert('', 'end', iid=str(tn),
                                    values=(tn, '', '', '', '', '', ''),
                                    tags=(tag,))
            for bn in range(1, self.boards_count + 1):
                tab_info = self._board_trees.get(bn)
                if tab_info:
                    t = tab_info['tree']
                    t.insert('', 'end', iid=str(tn), values=(
                        tn, '', '', '', '', '', '', '', '', '', ''
                    ), tags=(tag,))
            self.tables_count += 1
        self._refresh_count_labels()

    def _apply_snake_seating(self, pairs):
        tables = self.data['tables']
        for t in tables:
            t['north'] = ''
            t['south'] = ''
            t['east'] = ''
            t['west'] = ''
        for idx in range(0, len(pairs), 2):
            pair_ns = pairs[idx]
            pair_ew = pairs[idx + 1] if idx + 1 < len(pairs) else None
            table_idx = idx // 2
            if table_idx >= len(tables):
                break
            tn = tables[table_idx]['table_num']
            if table_idx % 2 == 0:
                tables[table_idx]['north'] = pair_ns['p1']
                tables[table_idx]['south'] = pair_ns['p2']
                if pair_ew:
                    tables[table_idx]['east'] = pair_ew['p1']
                    tables[table_idx]['west'] = pair_ew['p2']
            else:
                if pair_ew:
                    tables[table_idx]['north'] = pair_ew['p1']
                    tables[table_idx]['south'] = pair_ew['p2']
                tables[table_idx]['east'] = pair_ns['p1']
                tables[table_idx]['west'] = pair_ns['p2']

    def _refresh_tables_tree_and_boards(self):
        for t in self.data['tables']:
            tn = t['table_num']
            n, s, e, w = t.get('north', ''), t.get('south', ''), t.get('east', ''), t.get('west', '')
            three = t.get('three_person', False) or False
            ann_n, ann_s, ann_e, ann_w = self._annotate_for_inactive_pair(n, s, e, w, three)
            self.tables_tree.item(str(tn), values=(
                tn, ann_n, ann_s, ann_e, ann_w,
                '是' if three else '',
                t.get('start_board', ''),
            ))
            for bn in range(1, self.boards_count + 1):
                tab_info = self._board_trees.get(bn)
                if tab_info:
                    old_vals = list(tab_info['tree'].item(str(tn), 'values'))
                    old_vals[1] = n
                    old_vals[2] = s
                    tab_info['tree'].item(str(tn), values=tuple(old_vals))

    def _edit_table(self):
        sel = self.tables_tree.selection()
        if not sel:
            return
        table_num = int(sel[0])
        dlg = TableRosterDialog(self, self.project_dir, table_num, self.data, self.boards_count)
        self.wait_window(dlg)
        if dlg.result:
            for t in self.data['tables']:
                if t['table_num'] == table_num:
                    t['north'] = dlg.result.get('north', '')
                    t['south'] = dlg.result.get('south', '')
                    t['east'] = dlg.result.get('east', '')
                    t['west'] = dlg.result.get('west', '')
                    break

            raw_n = dlg.result.get('north', '')
            raw_s = dlg.result.get('south', '')
            raw_e = dlg.result.get('east', '')
            raw_w = dlg.result.get('west', '')
            three = dlg.result.get('three_person', False) or False
            ann_n, ann_s, ann_e, ann_w = self._annotate_for_inactive_pair(raw_n, raw_s, raw_e, raw_w, three)

            self.tables_tree.item(str(table_num), values=(
                table_num, ann_n, ann_s, ann_e, ann_w,
                '是' if three else '',
                dlg.result.get('start_board', ''),
            ))
            for bn in range(1, self.boards_count + 1):
                tab_info = self._board_trees.get(bn)
                if tab_info:
                    old_vals = list(tab_info['tree'].item(str(table_num), 'values'))
                    old_vals[1] = dlg.result.get('north', '')
                    old_vals[2] = dlg.result.get('south', '')
                    tab_info['tree'].item(str(table_num), values=tuple(old_vals))

    def _get_student_names(self):
        from . import students as s
        return [st['name'] for st in s.load_students(self.project_dir) if st.get('active', True)]

    def _build_table_tab(self, table_num):
        frame = ttk.Frame(self.table_notebook, padding=10)
        self.table_notebook.add(frame, text='桌%d' % table_num)

        top = ttk.Frame(frame)
        top.pack(fill='x', pady=(0, 5))

        table_info = None
        for t in self.data['tables']:
            if t['table_num'] == table_num:
                table_info = t
                break
        if not table_info:
            table_info = {'north': '', 'south': '', 'east': '', 'west': ''}

        names = 'N: %s  S: %s  |  E: %s  W: %s' % (
            table_info.get('north', ''), table_info.get('south', ''),
            table_info.get('east', ''), table_info.get('west', ''),
        )
        ttk.Label(top, text=names, font=('', 11, 'bold')).pack(side='left')

        tip = ttk.Label(frame, text='提示：请先在"标准结果"tab录入所有牌的标准结果。每副牌录入实际得分（南北视角），程序自动算分差和IMP。', foreground='gray')
        tip.pack(anchor='w', pady=5)

        cols = ('board', 'declarer', 'actual_score', 'contract_input', 'pure_contract', 'correct', 'lead', 'lead_ok')
        tree_frame = ttk.Frame(frame)
        tree_frame.pack(fill='both', expand=True)

        tree = ttk.Treeview(tree_frame, columns=cols, show='headings', height=25)
        for c, t, w, a in [
            ('board', '牌号', 50, 'center'),
            ('declarer', '默认庄', 60, 'center'),
            ('actual_score', '实际得分(NS)', 110, 'center'),
            ('contract_input', '定约输入(N4H+2)', 160, 'center'),
            ('pure_contract', '纯定约', 80, 'center'),
            ('correct', '定约正确', 75, 'center'),
            ('lead', '首引牌张', 90, 'center'),
            ('lead_ok', '首攻对?', 75, 'center'),
        ]:
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor=a)
        tree.tag_configure('odd', background='#f5f5f5')
        tree.tag_configure('even', background='#ffffff')
        tree.pack(side='left', fill='both', expand=True)

        scroll = ttk.Scrollbar(tree_frame, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')

        self._table_trees[table_num] = tree

        for i in range(1, self.boards_count + 1):
            declarer = declarer_by_board(i)
            board_data = self.data['boards'].get(i, {})
            row_data = board_data.get('table_rows', {}).get(table_num, {})
            if row_data.get('skip'):
                continue

            actual_score = row_data.get('actual_score', '') or ''
            contract_raw = row_data.get('contract_input', '') or ''
            lead = row_data.get('lead', '') or ''
            correct = row_data.get('contract_correct', '') or ''
            lead_ok = row_data.get('lead_ok')
            lead_ok_text = {'ok': '✓', 'err': '✗', 'bad_hand': '手外'}.get(lead_ok or '', '')

            display_lead = lead
            extra_tags = []
            if lead_ok == 'err' and lead:
                ci_disp = contract_raw
                if ci_disp and ci_disp[0] in 'NESW':
                    lead_pos = lead_seat(ci_disp[0])
                    lead_name = table_info.get(
                        {'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[lead_pos], '') or ''
                    if lead_name:
                        display_lead = lead + ' ' + lead_name
                extra_tags.append('lead_err')
            elif lead_ok == 'bad_hand' and lead:
                extra_tags.append('lead_bad')

            tag = 'odd' if (i - 1) % 2 == 1 else 'even'
            all_tags = (tag,) + tuple(extra_tags)
            tree.insert('', 'end', iid=str(i),
                        values=(i, declarer, actual_score, contract_raw, '', correct, display_lead, lead_ok_text),
                        tags=all_tags)

        tree.bind('<Double-1>', lambda e, tn=table_num: self._edit_board_entry(tn))
        tree.bind('<ButtonRelease-1>', lambda e, tn=table_num: self._on_table_click_lead_ok(e, tn))
        tree.bind('<Motion>', lambda e, tn=table_num: self._on_table_motion(e, tn))
        tree.bind('<Leave>', lambda e: self._hide_row_tooltip())

        save_row = ttk.Frame(frame)
        save_row.pack(fill='x', pady=5)
        ttk.Label(save_row, text='双击行编辑该副牌，单击最后一列下拉选择首攻对?', foreground='gray').pack(side='left')

    def _build_grade_tab(self):
        frame = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(frame, text='成绩汇总')

        top_bar = ttk.Frame(frame)
        top_bar.pack(fill='x', pady=(0, 5))
        ttk.Label(top_bar, text='数据实时计算：首引错误/手外处罚/定约正确加分/手动处罚 自动汇总 → IMP → VP',
                  foreground='gray').pack(side='left')

        bonus_bar = ttk.Frame(frame)
        bonus_bar.pack(fill='x', pady=(0, 5))
        ttk.Label(bonus_bar, text='定约正确加分（每场独立）：').pack(side='left')
        self._bonus_var = tk.IntVar(value=self.contract_correct_bonus)
        bonus_entry = ttk.Entry(bonus_bar, textvariable=self._bonus_var, width=6)
        bonus_entry.pack(side='left', padx=5)
        ttk.Label(bonus_bar, text='IMP/次', foreground='gray').pack(side='left')
        ttk.Button(bonus_bar, text='应用', command=self._apply_bonus).pack(side='left', padx=5)
        ttk.Label(bonus_bar, text='说明：定约正确的一方每副牌加 N IMP，N 由上方设定', foreground='gray').pack(side='left', padx=10)

        lead_bar = ttk.Frame(frame)
        lead_bar.pack(fill='x', pady=(0, 5))
        ttk.Label(lead_bar, text='首引自动判罚：').pack(side='left')
        ttk.Button(lead_bar, text='自动判罚首引', command=self._auto_check_all_lead_ok).pack(side='left', padx=5)
        ttk.Button(lead_bar, text='清除首引判罚', command=self._clear_all_lead_ok).pack(side='left', padx=5)
        ttk.Label(lead_bar, text='自动判罚 = 遍历所有桌/副牌，规则同 opening_lead.py，直接覆盖原 lead_ok', foreground='gray').pack(side='left', padx=10)

        top_frame = ttk.LabelFrame(frame, text='桌数据汇总（双击结算副数可编辑）', padding=6)
        top_frame.pack(fill='both', expand=True)

        cols = ('table', 'N', 'S', 'E', 'W', 'NS_IMP', 'EW_IMP', 'NS_adj', 'EW_adj',
                'NS_VP', 'EW_VP', 'done', 'settle')
        t = ttk.Treeview(top_frame, columns=cols, show='headings', height=12)
        for c, h, w in [
            ('table', '桌号', 45), ('N', '北', 70), ('S', '南', 70), ('E', '东', 70), ('W', '西', 70),
            ('NS_IMP', '南北IMP', 70), ('EW_IMP', '东西IMP', 70),
            ('NS_adj', '南北调整分', 80), ('EW_adj', '东西调整分', 80),
            ('NS_VP', '南北VP', 65), ('EW_VP', '东西VP', 65),
            ('done', '完成牌数', 65), ('settle', '结算副数', 65),
        ]:
            t.heading(c, text=h)
            t.column(c, width=w, anchor='center')
        t.tag_configure('odd', background='#f5f5f5')
        t.pack(fill='both', expand=True)
        t.bind('<Double-1>', self._on_grade_tree_double)
        self._grade_tree = t
        self._grade_edit_entry = None

        penalty_frame = ttk.LabelFrame(frame, text='手动处罚（每行一条，格式：桌号  内容  NS调整分  EW调整分）', padding=5)
        penalty_frame.pack(fill='x', pady=5)
        pcols = ('table', 'desc', 'ns', 'ew')
        pt = ttk.Treeview(penalty_frame, columns=pcols, show='headings', height=4)
        for c, h, w in [
            ('table', '桌号', 55), ('desc', '处罚内容', 280),
            ('ns', 'NS调整分', 75), ('ew', 'EW调整分', 75),
        ]:
            pt.heading(c, text=h)
            pt.column(c, width=w, anchor='center')
        pt.pack(side='left', fill='x', expand=True)
        pt.bind('<Double-1>', lambda e: self._edit_penalty_cell(e))
        self._penalty_tree = pt
        pbtn_frame = ttk.Frame(penalty_frame)
        pbtn_frame.pack(fill='y', side='left', padx=(8, 0))
        ttk.Button(pbtn_frame, text='添加行', command=self._add_penalty_row).pack(fill='x')
        ttk.Button(pbtn_frame, text='删除选中', command=self._del_penalty_row).pack(fill='x', pady=(5, 0))
        ttk.Button(pbtn_frame, text='应用处罚', command=self._apply_penalties).pack(fill='x', pady=(10, 0))

        bot_frame = ttk.LabelFrame(frame, text='个人统计', padding=6)
        bot_frame.pack(fill='both', expand=True, pady=(5, 0))

        pcols2 = ('pos', 'name', 'declarer', 'contract_ok', 'correct_rate', 'lead_err')
        pt2 = ttk.Treeview(bot_frame, columns=pcols2, show='headings', height=10)
        for c, h, w in [
            ('pos', '方位', 50), ('name', '姓名', 100),
            ('declarer', '做庄数', 65), ('contract_ok', '定约正确数', 80),
            ('correct_rate', '正确率', 70), ('lead_err', '首引错误数', 80),
        ]:
            pt2.heading(c, text=h)
            pt2.column(c, width=w, anchor='center')
        pt2.tag_configure('odd', background='#f5f5f5')
        pt2.pack(fill='both', expand=True)
        self._grade_pstats_tree = pt2

        self._grade_lead_errors = {tn: {'N': 0, 'S': 0, 'E': 0, 'W': 0}
                                    for tn in range(1, self.tables_count + 1)}

        self._refresh_grade()
        self._auto_detect_bad_hand()
        self._init_penalty_tree()
        self._refresh_grade()

    def _compute_adjustments(self):
        from .pbn_reader import lead_seat
        lead_errors_per_table = {tn: {'N': 0, 'S': 0, 'E': 0, 'W': 0}
                                  for tn in range(1, self.tables_count + 1)}
        bad_hand_adj = {tn: [0, 0] for tn in range(1, self.tables_count + 1)}
        contract_bonus_adj = {tn: [0, 0] for tn in range(1, self.tables_count + 1)}
        bonus = self.contract_correct_bonus
        for bn in range(1, self.boards_count + 1):
            board_info = self.data['boards'].get(bn, {})
            table_rows = board_info.get('table_rows', {})
            for tn in range(1, self.tables_count + 1):
                row = table_rows.get(tn, {})
                if row.get('skip'):
                    continue
                lok = row.get('lead_ok')
                if lok == 'err':
                    ci = row.get('contract_input', '')
                    decl = ci[0] if ci and ci[0] in 'NESW' else ''
                    if decl:
                        lead_pos = lead_seat(decl)
                        lead_errors_per_table[tn][lead_pos] += 1
                elif lok == 'bad_hand':
                    bad_hand_adj[tn][0] -= 1
                    bad_hand_adj[tn][1] -= 1
                if bonus and bonus != 0:
                    cc = row.get('contract_correct')
                    if cc in ('正确', 1):
                        ci = row.get('contract_input', '')
                        decl = ci[0] if ci and ci[0] in 'NESW' else ''
                        if decl in 'NS':
                            contract_bonus_adj[tn][0] += bonus
                        elif decl in 'EW':
                            contract_bonus_adj[tn][1] += bonus

        self._grade_lead_errors = lead_errors_per_table
        self._grade_bad_hand_adj = bad_hand_adj
        self._grade_contract_bonus_adj = contract_bonus_adj

        self._grade_auto_adj = {}
        raw_adj_map = self.data.get('_raw_adj_for_bonus', {})
        for tn in range(1, self.tables_count + 1):
            auto_ns = bad_hand_adj[tn][0] + contract_bonus_adj[tn][0]
            auto_ew = bad_hand_adj[tn][1] + contract_bonus_adj[tn][1]
            raw_pair = raw_adj_map.get(tn, (0, 0))
            raw_ns = raw_pair[0] if isinstance(raw_pair, tuple) else 0
            raw_ew = raw_pair[1] if isinstance(raw_pair, tuple) else 0
            exp_ns = raw_ns - auto_ns
            exp_ew = raw_ew - auto_ew
            self._grade_auto_adj[tn] = {
                'auto_ns': auto_ns, 'auto_ew': auto_ew,
                'raw_ns': raw_ns, 'raw_ew': raw_ew,
                'exp_ns': exp_ns, 'exp_ew': exp_ew,
            }

            if raw_pair != (0, 0) or raw_adj_map:
                if not hasattr(self, '_grade_inferred_exp'):
                    self._grade_inferred_exp = {}
                self._grade_inferred_exp[tn] = (exp_ns, exp_ew)

        if self.data.get('_is_old_format') == 'old':
            self.data['penalties'] = _normalize_old_penalties(
                self.data.get('penalties', []),
                self.tables_count,
                self._grade_auto_adj,
            )
            self.data.pop('_is_old_format', None)

        self.data['_raw_adj_for_bonus'] = {}
        self._grade_manual_penalty_adj = self._parse_manual_penalties()

    def _resolve_single_penalty(self, tn, raw_single):
        """当处罚文本只有一个分值时，对比该桌的期望值推断单方/双方处罚。"""
        info = self._grade_auto_adj.get(tn, {})
        exp_ns = info.get('exp_ns', 0)
        exp_ew = info.get('exp_ew', 0)

        if exp_ns == raw_single and exp_ew == raw_single:
            return raw_single, raw_single
        if exp_ns == raw_single and exp_ew == 0:
            return raw_single, 0
        if exp_ew == raw_single and exp_ns == 0:
            return 0, raw_single
        if exp_ns == raw_single and exp_ew == raw_single * 2:
            return raw_single, raw_single
        if exp_ew == raw_single and exp_ns == raw_single * 2:
            return raw_single, raw_single
        if exp_ns == 0 and exp_ew == 0:
            return raw_single, raw_single
        return raw_single, raw_single

    def _parse_manual_penalties(self):
        result = {tn: [0, 0] for tn in range(1, self.tables_count + 1)}
        for p in self.data.get('penalties', []):
            if '首引牌张不在首攻人手中' in p:
                continue
            table_nums = _extract_table_nums(p)
            if not table_nums:
                continue
            ns_v, ew_v, _, _ = _extract_penalty_scores(p)
            for tn in table_nums:
                if tn not in result:
                    continue
                if ns_v != 0:
                    result[tn][0] += ns_v
                if ew_v != 0:
                    result[tn][1] += ew_v
        return result

    def _apply_bonus(self):
        try:
            self.contract_correct_bonus = self._bonus_var.get()
        except (tk.TclError, ValueError):
            messagebox.showerror('错误', '请输入有效的整数')
            return
        self.data['contract_correct_bonus'] = self.contract_correct_bonus
        self._refresh_grade()
        messagebox.showinfo('已应用', '定约正确加分已设置为 %d IMP/次' % self.contract_correct_bonus)

    def _compute_board_sums(self):
        board_sums = {}
        for bn in range(1, self.boards_count + 1):
            board_info = self.data['boards'].get(bn, {})
            std_score = board_info.get('std_score')
            table_rows = board_info.get('table_rows', {})
            board_sums[bn] = {}
            for tn in range(1, self.tables_count + 1):
                row = table_rows.get(tn, {})
                raw_actual = row.get('actual_score')
                actual = None
                if raw_actual is not None and raw_actual != '':
                    try:
                        actual = float(raw_actual)
                    except (ValueError, TypeError):
                        actual = None
                board_sums[bn][tn] = {
                    'actual_score': actual,
                    'contract_input': row.get('contract_input', ''),
                    'lead': row.get('lead', ''),
                    'std_score': std_score,
                    'imp': None,
                    'completed': False,
                    'contract_correct': row.get('contract_correct'),
                }
                if row.get('skip'):
                    continue
                if actual is None or std_score is None:
                    continue
                score_diff = actual - std_score
                board_sums[bn][tn]['score_diff'] = score_diff
                board_sums[bn][tn]['imp'] = calc_imp(score_diff)
                board_sums[bn][tn]['completed'] = True
        return board_sums

    def _refresh_grade(self):
        self._compute_adjustments()
        board_sums = self._compute_board_sums()
        lead_penalty = self.cfg.get('lead_penalty_imp', 1) if self.cfg else 1

        for item in self._grade_tree.get_children():
            self._grade_tree.delete(item)

        for tn in range(1, self.tables_count + 1):
            table_info = self.data['tables'][tn - 1] if tn - 1 < len(self.data['tables']) else {}
            ns_adj = table_info.get('ns_adj', 0) or 0
            ew_adj = table_info.get('ew_adj', 0) or 0

            ns_imp_sum = 0
            completed = 0
            for bn in range(1, self.boards_count + 1):
                rd = board_sums[bn][tn]
                if rd.get('completed') and rd.get('imp') is not None:
                    ns_imp_sum += (rd.get('imp') or 0)
                    completed += 1
            ew_imp_sum = -ns_imp_sum

            le = self._grade_lead_errors.get(tn, {'N': 0, 'S': 0, 'E': 0, 'W': 0})
            ns_lead = (le.get('N', 0) + le.get('S', 0)) * lead_penalty
            ew_lead = (le.get('E', 0) + le.get('W', 0)) * lead_penalty

            bh = self._grade_bad_hand_adj.get(tn, [0, 0])
            cb = self._grade_contract_bonus_adj.get(tn, [0, 0])
            mp = self._grade_manual_penalty_adj.get(tn, [0, 0])
            total_ns_adj = ns_adj + bh[0] + cb[0] + mp[0]
            total_ew_adj = ew_adj + bh[1] + cb[1] + mp[1]
            ns_final = ns_imp_sum + total_ns_adj - ns_lead
            ew_final = ew_imp_sum + total_ew_adj - ew_lead

            if 'settle_boards' in table_info and table_info.get('settle_boards') is not None:
                settle = int(table_info['settle_boards'])
            else:
                settle = completed

            tag = 'odd' if (tn - 1) % 2 == 1 else 'even'
            if settle <= 0:
                ns_imp_disp = ew_imp_disp = ''
                ns_vp_disp = ew_vp_disp = ''
            else:
                try:
                    ns_vp, _ = calc_vp(ns_final, settle)
                    ew_vp, _ = calc_vp(ew_final, settle)
                except Exception:
                    ns_vp, ew_vp = 0, 0
                ns_imp_disp, ew_imp_disp = ns_final, ew_final
                ns_vp_disp, ew_vp_disp = round(ns_vp, 2), round(ew_vp, 2)

            self._grade_tree.insert('', 'end', iid=str(tn), values=(
                tn,
                table_info.get('north', ''), table_info.get('south', ''),
                table_info.get('east', ''), table_info.get('west', ''),
                ns_imp_disp, ew_imp_disp,
                total_ns_adj, total_ew_adj,
                ns_vp_disp, ew_vp_disp,
                completed,
                settle,
            ), tags=(tag,))

        self._refresh_grade_pstats(board_sums)

    def _refresh_grade_pstats(self, board_sums):
        for item in self._grade_pstats_tree.get_children():
            self._grade_pstats_tree.delete(item)

        for tn in range(1, self.tables_count + 1):
            table_info = self.data['tables'][tn - 1] if tn - 1 < len(self.data['tables']) else {}
            for pos in ['N', 'S', 'E', 'W']:
                name = table_info.get({'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[pos], '') or ''
                if not name:
                    continue
                declarer_count = 0
                contract_ok_count = 0
                for bn in range(1, self.boards_count + 1):
                    row = self.data['boards'].get(bn, {}).get('table_rows', {}).get(tn, {})
                    if row.get('skip'):
                        continue
                    ci = row.get('contract_input', '')
                    if ci and ci[0] == pos:
                        declarer_count += 1
                        cc = row.get('contract_correct')
                        if cc in ('正确', 1):
                            contract_ok_count += 1
                rate = '%.0f%%' % (contract_ok_count * 100 / declarer_count) if declarer_count else '-'
                lead_err = self._grade_lead_errors.get(tn, {}).get(pos, 0)
                tag = 'odd' if (tn * 4 + ['N', 'S', 'E', 'W'].index(pos)) % 2 == 1 else 'even'
                self._grade_pstats_tree.insert('', 'end', values=(
                    pos, name, declarer_count, contract_ok_count, rate, lead_err,
                ), tags=(tag,))

    def _on_grade_tree_double(self, event):
        region = self._grade_tree.identify('region', event.x, event.y)
        if region != 'cell':
            return
        col_id = self._grade_tree.identify_column(event.x)
        col_index = int(col_id.replace('#', '')) - 1
        cols = ('table', 'N', 'S', 'E', 'W', 'NS_IMP', 'EW_IMP', 'NS_adj', 'EW_adj',
                'NS_VP', 'EW_VP', 'done', 'settle')
        col_name = cols[col_index]
        if col_name != 'settle':
            return
        row_id = self._grade_tree.identify_row(event.y)
        if not row_id:
            return
        x, y, w, h = self._grade_tree.bbox(row_id, col_id)
        current = self._grade_tree.set(row_id, col_name)
        if self._grade_edit_entry:
            self._grade_edit_entry.destroy()
        entry = ttk.Entry(self._grade_tree)
        entry.insert(0, current)
        entry.select_range(0, 'end')
        entry.focus_set()
        entry.place(x=x, y=y, width=w, height=h)
        self._grade_edit_entry = entry

        def on_confirm(_e=None):
            val = entry.get().strip()
            try:
                v = int(val)
                if v < 0:
                    raise ValueError
            except ValueError:
                done_str = self._grade_tree.set(row_id, 'done')
                try:
                    v = int(done_str) if done_str else 0
                except ValueError:
                    v = 0
            table_info = self.data['tables'][int(row_id) - 1] if int(row_id) - 1 < len(self.data['tables']) else {}
            table_info['settle_boards'] = v
            self._grade_tree.set(row_id, col_name, str(v))
            self._grade_edit_entry.destroy()
            self._grade_edit_entry = None
            self._refresh_grade()

        def on_cancel(_e=None):
            if self._grade_edit_entry:
                self._grade_edit_entry.destroy()
                self._grade_edit_entry = None

        entry.bind('<Return>', on_confirm)
        entry.bind('<FocusOut>', on_confirm)
        entry.bind('<Escape>', on_cancel)

    def _init_penalty_tree(self):
        self._compute_adjustments()

        for item in self._penalty_tree.get_children():
            self._penalty_tree.delete(item)

        covered_tables = set()
        for line in self.data.get('penalties', []):
            table_nums = _extract_table_nums(line)
            if not table_nums:
                continue
            ns_v, ew_v, has_side, _ = _extract_penalty_scores(line)
            desc = self._strip_penalty_metadata(line)
            for tn in table_nums:
                disp_ns = str(ns_v) if ns_v != 0 else ''
                disp_ew = str(ew_v) if ew_v != 0 else ''
                self._penalty_tree.insert('', 'end', values=(str(tn), desc, disp_ns, disp_ew))
                covered_tables.add(tn)

        inferred = getattr(self, '_grade_inferred_exp', {})
        for tn in range(1, self.tables_count + 1):
            if tn in covered_tables:
                continue
            if tn in inferred:
                exp_ns, exp_ew = inferred[tn]
            else:
                info = self._grade_auto_adj.get(tn, {})
                exp_ns = info.get('exp_ns', 0)
                exp_ew = info.get('exp_ew', 0)
            if exp_ns != 0 or exp_ew != 0:
                disp_ns = str(exp_ns) if exp_ns != 0 else ''
                disp_ew = str(exp_ew) if exp_ew != 0 else ''
                self._penalty_tree.insert('', 'end', values=(str(tn), '', disp_ns, disp_ew))

    @staticmethod
    def _strip_penalty_metadata(line):
        s = re.sub(r'^第\s*[\d一二两三四五六七八九十]+\s*[、，,]\s*[\d一二两三四五六七八九十]+\s*桌\s*[：: ]*', '', line)
        s = re.sub(r'^第\s*[\d一二两三四五六七八九十]+\s*桌\s*[：: ]*', '', s)
        s = re.sub(r'^[\d一二两三四五六七八九十]+\s*[、，,]\s*[\d一二两三四五六七八九十]+\s*桌\s*[：: ]*', '', s)
        s = re.sub(r'^桌\s*[\d一二两三四五六七八九十]+\s*[：: ]*', '', s)
        s = re.sub(r'(?:南北|NS)\s*[+-]?\d+', '', s, flags=re.IGNORECASE)
        s = re.sub(r'(?:东西|EW)\s*[+-]?\d+', '', s, flags=re.IGNORECASE)
        s = re.sub(r'[，,]\s*-?\d+\s*$', '', s).strip()
        return s

    def _add_penalty_row(self):
        self._penalty_tree.insert('', 'end', values=('', '', '', ''))

    def _del_penalty_row(self):
        sel = self._penalty_tree.selection()
        for s in sel:
            self._penalty_tree.delete(s)

    def _edit_penalty_cell(self, event):
        region = self._penalty_tree.identify('region', event.x, event.y)
        if region != 'cell':
            return
        col_id = self._penalty_tree.identify_column(event.x)
        row_id = self._penalty_tree.identify_row(event.y)
        if not row_id:
            return
        x, y, w, h = self._penalty_tree.bbox(row_id, col_id)
        col_name = self._penalty_tree['columns'][int(col_id.replace('#', '')) - 1]
        current = self._penalty_tree.set(row_id, col_name)
        entry = ttk.Entry(self._penalty_tree)
        entry.insert(0, current)
        entry.select_range(0, 'end')
        entry.focus_set()
        entry.place(x=x, y=y, width=w, height=h)

        def on_confirm(_e=None):
            self._penalty_tree.set(row_id, col_name, entry.get())
            entry.destroy()

        def on_cancel(_e=None):
            entry.destroy()

        entry.bind('<Return>', on_confirm)
        entry.bind('<FocusOut>', on_confirm)
        entry.bind('<Escape>', on_cancel)

    def _apply_penalties(self):
        old_bad_hand_keys = set()
        for p in self.data.get('penalties', []):
            if '首引牌张不在首攻人手中' in p:
                m = re.search(r'第(\d+)桌.*?第(\d+)副', p)
                if m:
                    old_bad_hand_keys.add((int(m.group(2)), int(m.group(1))))

        self.data['penalties'] = []
        for item in self._penalty_tree.get_children():
            vals = self._penalty_tree.item(item, 'values')
            if not vals or all(str(v).strip() == '' for v in vals):
                continue
            tn, desc, ns, ew = [str(v).strip() for v in vals]
            if not tn:
                continue
            parts = [f'第{tn}桌']
            if desc:
                parts.append(desc)
            if ns:
                parts.append(f'NS{ns}')
            if ew:
                parts.append(f'EW{ew}')
            line = ' '.join(parts) if parts else None
            if line:
                self.data['penalties'].append(line)

        new_bad_hand_keys = set()
        for p in self.data.get('penalties', []):
            if '首引牌张不在首攻人手中' in p:
                m = re.search(r'第(\d+)桌.*?第(\d+)副', p)
                if m:
                    new_bad_hand_keys.add((int(m.group(2)), int(m.group(1))))

        removed = old_bad_hand_keys - new_bad_hand_keys
        if removed:
            for bn, tn in removed:
                board_info = self.data['boards'].get(bn, {})
                row = board_info.get('table_rows', {}).get(tn, {})
                if row.get('lead_ok') == 'bad_hand':
                    row['lead_ok'] = None
                    self._refresh_board_tree_row(bn, tn)
                    self._refresh_table_tree_row(tn, bn)

        self._grade_manual_penalty_adj = self._parse_manual_penalties()
        self._refresh_grade()

    def _edit_board_entry(self, table_num):
        self._cancel_pending_lead_ok()
        sel_tree = self._table_trees.get(table_num)
        if not sel_tree:
            return
        sel = sel_tree.selection()
        if not sel:
            return
        board_num = int(sel[0])
        current_vals = sel_tree.item(sel[0], 'values')

        std_var = self.standard_input_vars.get(board_num)
        std_text = std_var.get().strip() if std_var else ''
        if not std_text:
            if not messagebox.askyesno('提示',
                '第 %d 副牌的标准结果尚未录入。\n建议先录入标准结果再填成绩（否则无法判断定约是否正确）。\n\n是否继续？' % board_num):
                return

        dlg = BoardEntryDialog(self, board_num, self.data, table_num, self.standard_input_vars)
        self.wait_window(dlg)
        if dlg.result:
            r = dlg.result
            pure_contract = ''
            correct = ''
            if r.get('contract_input'):
                parsed = parse_result_string(r['contract_input'])
                if parsed:
                    pure_contract = parsed['pure_contract']
                    std_contracts = []
                    for part in re.split(r'[,/;]', std_text):
                        part = part.strip().upper()
                        if part:
                            p = parse_result_string(part)
                            if p:
                                std_contracts.append(p['pure_contract'])
                    correct = 1 if pure_contract in std_contracts else 0

            lok_val = r.get('lead_ok')
            lok_text = {'ok': '✓', 'err': '✗', 'bad_hand': '手外'}.get(lok_val or '', '')

            row_data = self.data['boards'].setdefault(board_num, {}).setdefault('table_rows', {}).setdefault(table_num, {})
            row_data['actual_score'] = r.get('actual_score', '')
            row_data['contract_input'] = r.get('contract_input', '')
            row_data['lead'] = r.get('lead', '')
            row_data['lead_ok'] = lok_val
            row_data['remark'] = r.get('remark', '')
            if correct != '':
                row_data['contract_correct'] = correct

            sel_tree.item(sel[0], values=(
                board_num,
                current_vals[1],
                r.get('actual_score', ''),
                r.get('contract_input', ''),
                pure_contract,
                correct,
                r.get('lead', ''),
                lok_text,
            ))

            tab_info = self._board_trees.get(board_num)
            if tab_info:
                t = tab_info['tree']
                try:
                    old = list(t.item(str(table_num), 'values'))
                    old[3] = r.get('actual_score', '')
                    old[6] = r.get('contract_input', '')
                    old[9] = r.get('lead', '')
                    old[10] = lok_text
                    t.item(str(table_num), values=tuple(old))
                except Exception:
                    pass

    def _save(self):
        lead_penalty = self.cfg.get('lead_penalty_imp', 1) if self.cfg else 1
        track_lead = self.cfg.get('track_opening_lead', False) if self.cfg else False
        bonus = self.contract_correct_bonus
        self.data['contract_correct_bonus'] = bonus

        tables = self.data['tables']
        boards_data = self.data['boards']

        board_sums = self._compute_board_sums()

        lead_errors_per_table = {tn: {'N': 0, 'S': 0, 'E': 0, 'W': 0} for tn in range(1, self.tables_count + 1)}
        bad_hand_adj = {tn: [0, 0] for tn in range(1, self.tables_count + 1)}
        contract_bonus_adj = {tn: [0, 0] for tn in range(1, self.tables_count + 1)}
        auto_penalties = []
        manual_penalty_adj = self._parse_manual_penalties()

        for bn in range(1, self.boards_count + 1):
            board_info = boards_data.get(bn, {})
            table_rows = board_info.get('table_rows', {})
            for tn in range(1, self.tables_count + 1):
                row = table_rows.get(tn, {})
                if row.get('skip'):
                    continue
                lok = row.get('lead_ok')
                if lok == 'err':
                    ci = row.get('contract_input', '')
                    decl = ci[0] if ci and ci[0] in 'NESW' else ''
                    if decl:
                        lead_pos = lead_seat(decl)
                        lead_errors_per_table[tn][lead_pos] += 1
                elif lok == 'bad_hand':
                    bad_hand_adj[tn][0] -= 1
                    bad_hand_adj[tn][1] -= 1
                    auto_penalties.append('第%d桌第%d副首引牌张不在首攻人手中，NS-1 EW-1' % (tn, bn))
                if bonus and bonus != 0:
                    cc = row.get('contract_correct')
                    if cc in ('正确', 1):
                        ci = row.get('contract_input', '')
                        decl = ci[0] if ci and ci[0] in 'NESW' else ''
                        if decl in 'NS':
                            contract_bonus_adj[tn][0] += bonus
                        elif decl in 'EW':
                            contract_bonus_adj[tn][1] += bonus

        try:
            wb = load_workbook(self.data['path'])
        except Exception:
            wb = Workbook()

        for sn in list(wb.sheetnames):
            ws = wb[sn]
            if sn == '成绩' or sn.isdigit():
                wb.remove(ws)

        lok_write_map = {'ok': '正确', 'err': '错误', 'bad_hand': '手外'}

        for bn in range(1, self.boards_count + 1):
            ws = wb.create_sheet(title=str(bn))
            ws.cell(1, 1, '桌号')
            ws.cell(1, 2, '分数')
            ws.cell(1, 3, '标准分')
            ws.cell(1, 4, '分差')
            ws.cell(1, 5, 'IMP')
            ws.cell(1, 6, '定约')
            ws.cell(1, 7, '首引')
            ws.cell(1, 8, '定约正确')
            ws.cell(1, 9, '首引检查')
            board_info = boards_data.get(bn, {})
            std_score = board_info.get('std_score')
            std_contract_header = (
                board_info.get('std_contract_full', '')
                or board_info.get('std_contract_raw', '')
                or ''
            )
            if std_contract_header:
                ws.cell(1, 6, std_contract_header)
            table_rows = board_info.get('table_rows', {})
            for tn in range(1, self.tables_count + 1):
                row_data = board_sums[bn][tn]
                ws.cell(tn + 1, 1, tn)
                actual = row_data['actual_score']
                if actual is not None and actual != '':
                    try:
                        ws.cell(tn + 1, 2, float(actual))
                    except (ValueError, TypeError):
                        ws.cell(tn + 1, 2, actual)
                if std_score is not None:
                    ws.cell(tn + 1, 3, std_score)
                if 'score_diff' in row_data:
                    ws.cell(tn + 1, 4, row_data['score_diff'])
                    ws.cell(tn + 1, 5, row_data['imp'])
                ws.cell(tn + 1, 6, row_data['contract_input'])
                tr = table_rows.get(tn, {})
                lok_val = tr.get('lead_ok')
                lead_val = row_data['lead']

                if lok_val == 'err' and lead_val:
                    ci_save = row_data.get('contract_input', '')
                    if ci_save and ci_save[0] in 'NESW':
                        decl = ci_save[0]
                        lead_pos = lead_seat(decl)
                        lead_name = tables[tn - 1].get(
                            {'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[lead_pos], '') or ''
                        if lead_name:
                            lead_val = lead_val + ' ' + lead_name
                ws.cell(tn + 1, 7, lead_val)

                if lok_val in ('err', 'bad_hand') and lead_val:
                    ws.cell(tn + 1, 7).font = Font(size=BOARD_FONT_SIZE, color='FFFF0000')

                cc = row_data.get('contract_correct')
                if cc is not None:
                    ws.cell(tn + 1, 8, 1 if cc in ('正确', True, 1) else 0)

                if lok_val:
                    ws.cell(tn + 1, 9, lok_write_map.get(lok_val, ''))

            for letter, width in BOARD_COL_WIDTHS.items():
                ws.column_dimensions[letter].width = width
            center = Alignment(horizontal='center', vertical='center')
            for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=9):
                for cell in row:
                    cell.alignment = center
                    if cell.font.size != BOARD_FONT_SIZE:
                        cell.font = Font(size=BOARD_FONT_SIZE, name=cell.font.name or '等线', bold=cell.font.bold)

        grade_ws = wb.create_sheet(title='成绩', index=0)
        headers = ['桌号', '北', '南', '东', '西',
                   '南北IMP', '东西IMP', '南北调整分', '东西调整分',
                   '南北VP', '东西VP', '完成牌数', '结算副数']
        for c_idx, h in enumerate(headers, 1):
            if h:
                grade_ws.cell(1, c_idx, h)

        pstats_group_size = self.tables_count

        for tn in range(1, self.tables_count + 1):
            table_info = tables[tn - 1] if tn - 1 < len(tables) else {}
            ns_adj = table_info.get('ns_adj', 0) or 0
            ew_adj = table_info.get('ew_adj', 0) or 0

            ns_imp_sum = 0
            ew_imp_sum = 0
            completed = 0
            for bn in range(1, self.boards_count + 1):
                rd = board_sums[bn][tn]
                if rd.get('completed') and rd.get('imp') is not None:
                    ns_imp_sum += rd['imp']
                    completed += 1
            ew_imp_sum = -ns_imp_sum

            lead_err = lead_errors_per_table.get(tn, {'N': 0, 'S': 0, 'E': 0, 'W': 0})
            ns_lead_total = (lead_err.get('N', 0) + lead_err.get('S', 0)) * lead_penalty
            ew_lead_total = (lead_err.get('E', 0) + lead_err.get('W', 0)) * lead_penalty

            bh = bad_hand_adj.get(tn, [0, 0])
            cb = contract_bonus_adj.get(tn, [0, 0])
            mp = manual_penalty_adj.get(tn, [0, 0])
            total_ns_adj = ns_adj + bh[0] + cb[0] + mp[0]
            total_ew_adj = ew_adj + bh[1] + cb[1] + mp[1]
            ns_final = ns_imp_sum + total_ns_adj - ns_lead_total
            ew_final = ew_imp_sum + total_ew_adj - ew_lead_total

            if 'settle_boards' in table_info and table_info.get('settle_boards') is not None:
                settle_boards = int(table_info['settle_boards'])
            else:
                settle_boards = completed

            if settle_boards <= 0:
                ns_final_val = ew_final_val = None
                ns_vp_val = ew_vp_val = None
            else:
                try:
                    ns_vp_val, _ = calc_vp(ns_final, settle_boards)
                    ew_vp_val, _ = calc_vp(ew_final, settle_boards)
                except Exception:
                    ns_vp_val, ew_vp_val = 0, 0
                ns_final_val = ns_final
                ew_final_val = ew_final

            r = tn + 1
            grade_ws.cell(r, 1, tn)
            grade_ws.cell(r, 2, table_info.get('north', ''))
            grade_ws.cell(r, 3, table_info.get('south', ''))
            grade_ws.cell(r, 4, table_info.get('east', ''))
            grade_ws.cell(r, 5, table_info.get('west', ''))
            grade_ws.cell(r, 6, ns_final_val)
            grade_ws.cell(r, 7, ew_final_val)
            grade_ws.cell(r, 8, total_ns_adj)
            grade_ws.cell(r, 9, total_ew_adj)
            grade_ws.cell(r, 10, round(ns_vp_val, 2) if ns_vp_val is not None else None)
            grade_ws.cell(r, 11, round(ew_vp_val, 2) if ew_vp_val is not None else None)
            grade_ws.cell(r, 12, completed)
            grade_ws.cell(r, 13, settle_boards)

        penalty_row = self.tables_count + 3
        penalty_end = penalty_row
        for p in self.data.get('penalties', []):
            grade_ws.cell(penalty_end, 1, p)
            penalty_end += 1
        if penalty_end > penalty_row:
            for pr in range(penalty_row, penalty_end):
                grade_ws.merge_cells(start_row=pr, start_column=1, end_row=pr, end_column=12)

        header_offset = penalty_end + 1
        grade_ws.cell(header_offset, 2, '牌手')
        grade_ws.cell(header_offset, 3, '做庄数')
        grade_ws.cell(header_offset, 4, '定约正确数')
        grade_ws.cell(header_offset, 5, '定约正确率')
        grade_ws.cell(header_offset, 6, '首引错误数')

        positions = ['N', 'S', 'E', 'W']
        for p_idx, pos in enumerate(positions):
            for tn in range(1, self.tables_count + 1):
                table_info = tables[tn - 1] if tn - 1 < len(tables) else {}
                name = table_info.get({'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[pos], '') or ''
                if not name:
                    continue

                declarer_count = 0
                contract_ok_count = 0
                for bn in range(1, self.boards_count + 1):
                    row = boards_data.get(bn, {}).get('table_rows', {}).get(tn, {})
                    if row.get('skip'):
                        continue
                    ci = row.get('contract_input', '')
                    if ci and ci[0] == pos:
                        declarer_count += 1
                        cc = row.get('contract_correct')
                        if cc in ('正确', 1):
                            contract_ok_count += 1

                correct_rate = round(contract_ok_count / declarer_count, 2) if declarer_count > 0 else None
                lead_err = lead_errors_per_table.get(tn, {}).get(pos, 0)

                r = header_offset + 1 + p_idx * pstats_group_size + (tn - 1)
                grade_ws.cell(r, 2, name)
                grade_ws.cell(r, 3, declarer_count)
                grade_ws.cell(r, 4, contract_ok_count)
                if correct_rate is not None:
                    grade_ws.cell(r, 5, correct_rate)
                grade_ws.cell(r, 6, lead_err if lead_err else 0)

        bonus_row = grade_ws.max_row + 2
        grade_ws.cell(bonus_row, 1, '定约正确加分: %d' % bonus)
        grade_ws.merge_cells(start_row=bonus_row, start_column=1, end_row=bonus_row, end_column=12)

        for letter, width in GRADE_COL_WIDTHS.items():
            grade_ws.column_dimensions[letter].width = width
        center = Alignment(horizontal='center', vertical='center')
        for row in grade_ws.iter_rows(min_row=1, max_row=grade_ws.max_row, max_col=grade_ws.max_column):
            for cell in row:
                cell.alignment = center
                cell.font = Font(size=GRADE_FONT_SIZE, name=cell.font.name or '等线', bold=cell.font.bold)

        match_path = self.data['path']
        try:
            if os.path.exists(match_path):
                os.remove(match_path)
            wb.save(match_path)
        except Exception as e:
            messagebox.showerror('保存失败', str(e))
            return

        messagebox.showinfo('保存成功', '已保存到:\n%s' % match_path)

    def _save_and_sync(self):
        self._save()
        try:
            from src.score_summary import sync_score_summary
            n = sync_score_summary(self.project_dir)
            messagebox.showinfo('保存并同步', 'match%d 已保存\n汇总表已同步（共 %d 场）' % (self.match_number, n))
        except Exception as e:
            messagebox.showerror('同步失败', '保存成功但同步汇总表时出错:\n%s' % e)

    def _gen_board_table(self):
        import os as _os
        import tkinter.filedialog as _filedialog
        from . import project as p
        from . import pbn_reader as pbn

        board_dir = _os.path.join(self.project_dir, '牌型表')
        _os.makedirs(board_dir, exist_ok=True)

        default_pbn = _os.path.join(board_dir, '%d.pbn' % self.match_number)
        if _os.path.isfile(default_pbn):
            pbn_path = default_pbn
        else:
            pbn_path = _filedialog.askopenfilename(
                title='未找到 %d.pbn，请选择 PBN 文件' % self.match_number,
                initialdir=board_dir,
                filetypes=[('PBN 文件', '*.pbn'), ('所有文件', '*.*')]
            )
            if not pbn_path:
                return

        try:
            pbn_boards = pbn.parse_pbn_file(pbn_path)
            total_boards = len(pbn_boards)
            match_path = p.get_match_path(self.project_dir, self.match_number)

            if not _os.path.isfile(match_path):
                p.create_match_file(self.project_dir, self.match_number, total_boards, 0)
            else:
                import openpyxl as _oxl
                _wb = _oxl.load_workbook(match_path)
                existing = set()
                for sn in _wb.sheetnames:
                    if sn.isdigit():
                        existing.add(int(sn))
                for b in range(1, total_boards + 1):
                    if b not in existing:
                        ws = _wb.create_sheet(title=str(b))
                        for c, h in enumerate(['桌号', '分数', '标准分', '分差', 'IMP',
                                               '', '首引', '定约正确', '首引检查'], 1):
                            ws.cell(row=1, column=c, value=h)
                _wb.save(match_path)

            _, count = p.generate_board_table(self.project_dir, self.match_number, pbn_path)
        except Exception as e:
            messagebox.showerror('生成失败', str(e))
            return

        self.data = load_match_data(self.project_dir, self.match_number) or self.data
        self.boards_count = len(self.data['boards'])
        self.pbn_boards = pbn_boards
        self.count_labels['boards'].config(text='牌数: %d' % self.boards_count)

        self._refresh_standard_tab()

        messagebox.showinfo('生成成功', '牌型表已生成（%d 副）\n庄位已填入每副牌的标准结果位' % count)

    def _refresh_standard_tab(self):
        """重新读取 self.data 后，刷新标准结果 tab 的行（不重建整个 UI）。"""
        tree = getattr(self, 'standard_tree', None)
        if tree is None:
            return
        existing_iids = set(tree.get_children())
        new_boards = set(range(1, self.boards_count + 1))

        for bn_str in existing_iids:
            bn = int(bn_str)
            if bn > self.boards_count:
                tree.delete(bn_str)
                self._standard_items.pop(bn, None)
                self.standard_input_vars.pop(bn, None)

        for bn in range(1, self.boards_count + 1):
            bn_str = str(bn)
            board_data = self.data['boards'].get(bn, {})
            inferred = board_data.get('std_contract_full', '') or board_data.get('std_contract_raw', '')
            default_declarer = declarer_by_board(bn)

            if bn_str in existing_iids:
                item = self._standard_items[bn]
                var = self.standard_input_vars.get(bn)
                if var is None:
                    var = tk.StringVar(value=str(inferred) if inferred else '')
                    self.standard_input_vars[bn] = var
                    var.trace_add('write', lambda *a, b=bn: self._on_standard_input(b))
                else:
                    var.set(str(inferred) if inferred else '')
                self._update_standard_row(bn)
            else:
                input_var = tk.StringVar(value=str(inferred) if inferred else '')
                self.standard_input_vars[bn] = input_var
                row_idx = bn - 1
                tag = 'odd' if row_idx % 2 == 1 else 'even'
                item = tree.insert('', 'end', iid=bn_str, values=(
                    bn, default_declarer, '', '', ''
                ), tags=(tag,))
                input_var.trace_add('write', lambda *a, b=bn: self._on_standard_input(b))
                tree.set(item, 'input', str(inferred) if inferred else '')
                self._standard_items[bn] = item
                self._update_standard_row(bn)


class BatchStandardDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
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
        self.title('桌%d - 第 %d 副' % (table_num, board_num))
        self.result = None
        self.transient(parent)
        self.grab_set()

        row_data = match_data['boards'].get(board_num, {}).get('table_rows', {}).get(table_num, {})
        ci = row_data.get('contract_input', '') or ''
        declarer = ci[0] if ci and ci[0] in 'NESW' else declarer_by_board(board_num)

        ttk.Label(self, text='牌号: %d  庄家: %s' % (board_num, declarer),
                  font=('', 11, 'bold')).grid(row=0, column=0, columnspan=3, padx=15, pady=10, sticky='w')

        ttk.Label(self, text='实际得分(NS视角):').grid(row=1, column=0, padx=15, pady=5, sticky='e')
        self.score_var = tk.StringVar(value=str(row_data.get('actual_score', '') or ''))
        ttk.Entry(self, textvariable=self.score_var, width=15).grid(row=1, column=1, sticky='w')

        ttk.Label(self, text='定约输入(如 N4H+2):').grid(row=2, column=0, padx=15, pady=5, sticky='e')
        self.contract_var = tk.StringVar(value=ci)
        ttk.Entry(self, textvariable=self.contract_var, width=20).grid(row=2, column=1, sticky='w')

        ttk.Label(self, text='首引牌张:').grid(row=3, column=0, padx=15, pady=5, sticky='e')
        self.lead_var = tk.StringVar(value=str(row_data.get('lead', '') or ''))
        ttk.Entry(self, textvariable=self.lead_var, width=15).grid(row=3, column=1, sticky='w')

        cur_lok = row_data.get('lead_ok')
        self.lead_ok_var = tk.StringVar(value=cur_lok or '')
        lead_row = ttk.Frame(self)
        lead_row.grid(row=4, column=0, columnspan=3, padx=15, pady=5, sticky='w')
        ttk.Label(lead_row, text='首引检查:').pack(side='left', padx=(0, 5))
        for val, label, color in [('', '不检查', 'black'), ('ok', '✓正确', '#008800'),
                                  ('err', '✗错误', '#cc0000'), ('bad_hand', '手外', '#cc6600')]:
            rb = ttk.Radiobutton(lead_row, text=label, variable=self.lead_ok_var, value=val)
            rb.pack(side='left', padx=4)

        ttk.Label(self, text='备注:').grid(row=5, column=0, padx=15, pady=5, sticky='e')
        self.remark_var = tk.StringVar(value=str(row_data.get('remark', '') or ''))
        ttk.Entry(self, textvariable=self.remark_var, width=30).grid(row=5, column=1, sticky='w')

        std_text = standard_vars.get(board_num, tk.StringVar()).get()
        ttk.Label(self, text='当前标准结果: %s' % (std_text or '(未录入)'),
                  foreground='gray').grid(row=6, column=0, columnspan=2, padx=15, pady=10, sticky='w')

        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=7, column=0, columnspan=3, pady=20)
        ttk.Button(btn_frame, text='确定', command=self._ok).pack(side='left', padx=10)
        ttk.Button(btn_frame, text='取消', command=self.destroy).pack(side='left', padx=10)

    def _ok(self):
        lok = self.lead_ok_var.get().strip() or None
        self.result = {
            'actual_score': self.score_var.get().strip(),
            'contract_input': self.contract_var.get().strip(),
            'lead': self.lead_var.get().strip(),
            'lead_ok': lok,
            'remark': self.remark_var.get().strip(),
        }
        self.destroy()


class SeatingAutoDialog(tk.Toplevel):
    def __init__(self, parent, pairs, tables_count, all_students):
        super().__init__(parent)
        self.title('自动填写座位 - 搭档排序')
        self.result = None
        self.transient(parent)
        self.grab_set()
        self.tables_count = tables_count
        self.all_students = all_students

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

        self._render_rows()

        row_btns = ttk.Frame(self, padding=(10, 0))
        row_btns.pack(fill='x', pady=5)
        ttk.Button(row_btns, text='上移', command=lambda: self._move(-1)).pack(side='left', padx=3)
        ttk.Button(row_btns, text='下移', command=lambda: self._move(1)).pack(side='left', padx=3)
        ttk.Button(row_btns, text='删除', command=self._delete_selected).pack(side='left', padx=3)

        tip = ttk.Label(self, text=self._format_tip(), foreground='gray', padding=10)
        tip.pack(anchor='w')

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

    def _ok(self):
        if len(self.pairs) < 2:
            messagebox.showwarning('提示', '至少需要 2 个搭档对才能排座位')
            return
        self.result = [dict(p) for p in self.pairs]
        self.destroy()


class AddPartnerDialog(tk.Toplevel):
    def __init__(self, parent, available_students, available_count):
        super().__init__(parent)
        self.title('添加新搭档')
        self.result = None
        self.transient(parent)
        self.grab_set()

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
        parent = self.transient()
        if parent:
            x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
            y = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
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