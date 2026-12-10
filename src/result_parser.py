import re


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
    if m:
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
            'has_result': True,
        }
    m2 = re.match(r'^([NESW])([1-7])([CDHNS]T?)$', s)
    if m2:
        declarer, level, suit = m2.groups()
        if suit == 'T':
            suit = 'NT'
        return {
            'declarer': declarer,
            'level': int(level),
            'suit': suit,
            'sign': None,
            'tricks': None,
            'pure_contract': declarer + level + suit,
            'has_result': False,
        }
    return None