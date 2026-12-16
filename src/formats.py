from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter


def strip_excel_tables(wb):
    for ws in wb.worksheets:
        ws._tables.clear()


def _char_width(c):
    if ord(c) > 127:
        return 2.0
    return 1.0


def _estimate_col_width(ws, col, header_width=0, min_width=0, max_width=None):
    max_w = header_width
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, col).value
        if v is None:
            continue
        s = str(v)
        w = sum(_char_width(c) for c in s) * 1.25 + 2.0
        if w > max_w:
            max_w = w
    if min_width and max_w < min_width:
        max_w = min_width
    if max_width and max_w > max_width:
        max_w = max_width
    return max_w

DEFAULT_FONT_NAME = '等线'
CENTER_ALIGN = Alignment(horizontal='center', vertical='center')


SUMMARY_SHEET_FORMATS = {
    '课堂打牌': {'font_size': 32},
    '定约选择': {'font_size': 18},
    '首引': {'font_size': 18},
    '课后练习': {'font_size': 18},
    '课后练习完成': {'font_size': 18},
}


MATCH_SHEET_FORMATS = {
    '成绩': {'font_size': 16},
    'board': {'font_size': 24},
}

BOARD_FONT_SIZE = MATCH_SHEET_FORMATS['board']['font_size']
GRADE_FONT_SIZE = MATCH_SHEET_FORMATS['成绩']['font_size']


BOARD_COL_WIDTHS = {
    'A': 10.25, 'B': 13.0, 'C': 14.625, 'D': 10.625, 'E': 9.0,
    'F': 14.375, 'G': 10.25, 'H': 9.0, 'I': 10.5,
}

GRADE_COL_WIDTHS = {
    'A': 7.0, 'B': 9.625, 'C': 10.5, 'D': 9.625, 'E': 10.5,
    'F': 9.625, 'G': 10.5, 'H': 9.625, 'I': 10.5, 'J': 11.5,
    'K': 11.75, 'L': 15.375, 'M': 13.0, 'N': 10.125, 'O': 13.0,
    'P': 12.5, 'Q': 12.5, 'R': 14.0, 'S': 9.625, 'T': 10.5,
}


def _font(size, bold=False):
    return Font(name=DEFAULT_FONT_NAME, size=size, bold=bold)


def apply_board_format(ws, table_count=None):
    size = MATCH_SHEET_FORMATS['board']['font_size']
    for letter, width in BOARD_COL_WIDTHS.items():
        ws.column_dimensions[letter].width = width
    row_end = (table_count or ws.max_row - 1) + 1
    for row in ws.iter_rows(min_row=1, max_row=row_end, max_col=ws.max_column):
        for cell in row:
            cell.font = _font(size, bold=(cell.row == 1))
            cell.alignment = CENTER_ALIGN


def apply_grade_format(ws):
    size = MATCH_SHEET_FORMATS['成绩']['font_size']
    for letter, width in GRADE_COL_WIDTHS.items():
        ws.column_dimensions[letter].width = width
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.font = _font(size, bold=(cell.row == 1))
            cell.alignment = CENTER_ALIGN


def apply_summary_format(ws, sheet_name):
    cfg = SUMMARY_SHEET_FORMATS.get(sheet_name, {'font_size': 18})
    size = cfg['font_size']

    last_col = 0
    for c in range(ws.max_column, 0, -1):
        for r in range(1, ws.max_row + 1):
            if ws.cell(r, c).value is not None:
                last_col = c
                break
        if last_col:
            break

    last_row = 0
    for r in range(ws.max_row, 0, -1):
        for c in range(1, last_col + 1):
            if ws.cell(r, c).value is not None:
                last_row = r
                break
        if last_row:
            break

    thin = Side(style='thin', color='000000')
    thick = Side(style='thick', color='000000')

    for row in ws.iter_rows(min_row=1, max_row=last_row or ws.max_row, max_col=last_col or ws.max_column):
        for cell in row:
            cell.font = _font(size, bold=(cell.row == 1))
            cell.alignment = CENTER_ALIGN

            l_border = thick if cell.column == 1 else thin
            r_border = thick if cell.column == (last_col or ws.max_column) else thin
            t_border = thick if cell.row == 1 else thin
            b_border = thick if cell.row == (last_row or ws.max_row) else thin
            cell.border = Border(left=l_border, right=r_border, top=t_border, bottom=b_border)

    scale = size / 11.0

    if sheet_name in ('课后练习', '课后练习完成'):
        c1_width = _estimate_col_width(ws, 1, header_width=6.0, min_width=8.0, max_width=20.0) * scale
        ws.column_dimensions['A'].width = c1_width
        c2_hdr = 6.0 if sheet_name == '课后练习' else 8.0
        c2_width = _estimate_col_width(ws, 2, header_width=c2_hdr, min_width=6.0, max_width=12.0) * scale
        ws.column_dimensions['B'].width = c2_width
        for c in range(3, (last_col or ws.max_column) + 1):
            letter = get_column_letter(c)
            ws.column_dimensions[letter].width = 6.5 * scale
    elif sheet_name in ('课堂打牌', '定约选择'):
        col_widths = []
        for c in range(1, (last_col or ws.max_column) + 1):
            w = _estimate_col_width(ws, c, header_width=6.0, min_width=5.5, max_width=30.0)
            col_widths.append((c, w * scale))

        MAX_TOTAL = 250.0 * scale
        MIN_MATCH = 6.0 * scale

        match_cols = [(c, w) for c, w in col_widths
                      if ws.cell(1, c).value is not None
                      and str(ws.cell(1, c).value).strip().isdigit()]
        fixed_cols = [(c, w) for c, w in col_widths if c not in [mc for mc, _ in match_cols]]

        total = sum(w for _, w in col_widths)
        if total > MAX_TOTAL and match_cols:
            total_fixed = sum(w for _, w in fixed_cols)
            total_match_avail = MAX_TOTAL - total_fixed
            n_match = len(match_cols)
            if total_match_avail >= MIN_MATCH * n_match:
                match_total_original = sum(w for _, w in match_cols)
                ratio = total_match_avail / match_total_original
                match_cols = [(c, max(MIN_MATCH, w * ratio)) for c, w in match_cols]
            else:
                per = max(MIN_MATCH, MAX_TOTAL / n_match)
                match_cols = [(c, per) for c, _ in match_cols]
            col_widths = fixed_cols + match_cols

        for c, w in col_widths:
            ws.column_dimensions[get_column_letter(c)].width = w
    else:
        for c in range(1, (last_col or ws.max_column) + 1):
            letter = get_column_letter(c)
            w = _estimate_col_width(ws, c, header_width=6.0, min_width=5.5, max_width=25.0) * scale
            ws.column_dimensions[letter].width = w

DIRS = ['N', 'E', 'S', 'W']
PARTNER = {'N': 'S', 'S': 'N', 'E': 'W', 'W': 'E'}


def pinyin_key(name):
    try:
        from pypinyin import lazy_pinyin
        return ''.join(lazy_pinyin(name))
    except Exception:
        return name


def declarer_by_board(board_num):
    return DIRS[(board_num - 1) % 4]


def lead_seat(declarer):
    return DIRS[(DIRS.index(declarer) + 1) % 4]


def is_valid_three_table(table_info):
    """判断三人桌的起始牌号是否有效（四人桌一律返回 True）。

    两个条件必须同时满足：
    1. start_board 是有效正整数
    2. 起始牌号对应的明手方位 = 桌名单里的实际空缺方位
    """
    occupied = [
        pos for pos in ['N', 'E', 'S', 'W']
        if str(table_info.get({'N': 'north', 'E': 'east', 'S': 'south', 'W': 'west'}[pos], '') or '').strip()
    ]
    if len(occupied) != 3:
        return True
    sb_str = str(table_info.get('start_board', '') or '').strip()
    if not sb_str.isdigit():
        return False
    sb_int = int(sb_str)
    if sb_int < 1:
        return False
    decl_start = declarer_by_board(sb_int)
    dummy_expected = PARTNER[decl_start]
    empty_positions = [p for p in ['N', 'E', 'S', 'W'] if p not in occupied]
    if len(empty_positions) != 1:
        return False
    return empty_positions[0] == dummy_expected