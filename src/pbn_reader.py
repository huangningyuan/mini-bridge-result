import os
import re

from openpyxl import Workbook
from openpyxl.styles import Border, Font, Alignment, PatternFill, Side
from openpyxl.utils import get_column_letter

from .formats import DIRS, PARTNER


SUIT_SYMBOLS = {'S': '♠', 'H': '♥', 'D': '♦', 'C': '♣'}


def pbn_path_for_match(project_dir, match_number):
    pbn_dir = os.path.join(project_dir, '牌型表')
    if not os.path.isdir(pbn_dir):
        return None
    candidates = []
    for fname in os.listdir(pbn_dir):
        m = re.match(r'^(\d+)\.pbn$', fname, re.IGNORECASE)
        if m and int(m.group(1)) == match_number:
            candidates.append(os.path.join(pbn_dir, fname))
    if candidates:
        return sorted(candidates)[0]
    all_pbn = [os.path.join(pbn_dir, f) for f in os.listdir(pbn_dir)
               if f.lower().endswith('.pbn')]
    if all_pbn:
        return sorted(all_pbn)[0]
    return None


def parse_deal(deal_str):
    m = re.match(r'([NESW]):(.+)', deal_str.strip())
    if not m:
        return None
    dealer = m.group(1)
    hands_str = m.group(2)
    parts = hands_str.split()
    if len(parts) != 4:
        return None
    dirs_in_order = [dealer]
    cur = dealer
    for _ in range(3):
        cur = next_seat(cur)
        dirs_in_order.append(cur)
    hands = {}
    for d, h in zip(dirs_in_order, parts):
        hands[d] = _parse_hand(h)
    return {'dealer': dealer, 'hands': hands}


def _parse_hand(hand_str):
    suits = hand_str.split('.')
    result = {}
    for suit_code, suit_str in zip(['S', 'H', 'D', 'C'], suits):
        if suit_str:
            result[suit_code] = suit_str
        else:
            result[suit_code] = ''
    return result


def parse_pbn_file(path):
    boards = {}
    if not path or not os.path.exists(path):
        return boards

    with open(path, 'r', encoding='utf-8', errors='replace') as f:
        content = f.read()

    current_board = None
    current_dealer = None
    current_deal = None

    for line in content.splitlines():
        line = line.strip()

        m = re.match(r'\[Board\s+"(\d+)"\]', line)
        if m:
            if current_board is not None and current_deal:
                boards[current_board] = {
                    'board_num': current_board,
                    'dealer': current_dealer,
                    'deal': current_deal,
                }
            current_board = int(m.group(1))
            current_dealer = None
            current_deal = None
            continue

        m = re.match(r'\[Dealer\s+"([NESW])"\]', line)
        if m:
            current_dealer = m.group(1)
            continue

        m = re.match(r'\[Deal\s+"(.+?)"\]', line)
        if m:
            parsed = parse_deal(m.group(1))
            if parsed:
                current_deal = parsed
                if current_dealer is None:
                    current_dealer = parsed['dealer']
            continue

    if current_board is not None and current_deal:
        boards[current_board] = {
            'board_num': current_board,
            'dealer': current_dealer,
            'deal': current_deal,
        }

    return boards


def next_seat(direction):
    return DIRS[(DIRS.index(direction) + 1) % 4]


def lead_seat(declarer):
    return next_seat(declarer)


def card_suit(card):
    """从 'DK'、'ST'、'H9' 这种牌张字符串里提取花色字母 (S/H/D/C)。找不到返回 None。"""
    if not card:
        return None
    card = card.strip().upper()
    if len(card) >= 2 and card[0] in 'SHDC':
        return card[0]
    return None


def _card_rank(card):
    """从 'DK'、'ST'、'S10' 里提取点数字符 (2-9, T, J, Q, K, A)。'10' 归一化为 'T'。"""
    if not card:
        return None
    card = card.strip().upper()
    if len(card) >= 2 and card[0] in 'SHDC':
        rank = card[1:]
        if rank == '10':
            rank = 'T'
        return rank
    return None


def _hand_has_card(hand, suit_code, rank):
    """检查某手牌某花色是否包含指定点数。hand = {'S':'KQ', 'H':'A', ...}，rank = 'K'/'T'/'3'。"""
    if not hand or not suit_code or not rank:
        return False
    suit_str = hand.get(suit_code, '') or ''
    if not suit_str:
        return False
    return rank in suit_str


def is_lead_out_of_hand(board_info, declarer, lead_card):
    """检测首引牌张是否不在理论首攻人手中（bad_hand）。
    返回 True = 手外（方位错或牌张不在手中），False = 在首攻人手里，None = 无法判断。
    """
    if not board_info or not board_info.get('deal'):
        return None
    if not declarer or declarer not in 'NESW':
        return None
    suit = card_suit(lead_card)
    rank = _card_rank(lead_card)
    if not suit or not rank:
        return None
    leader = lead_seat(declarer)
    hands = board_info['deal']['hands']
    leader_hand = hands.get(leader, {})
    if not leader_hand:
        return None
    return not _hand_has_card(leader_hand, suit, rank)


def render_hand_suit(hand, suit_code):
    cards = hand.get(suit_code, '')
    if not cards:
        return '-'
    return cards


def render_board_text(board_info, declarer=None):
    if not board_info or not board_info.get('deal'):
        return '(无牌型数据)'

    dealer = board_info['dealer']
    deal = board_info['deal']
    hands = deal['hands']

    if declarer:
        leader = lead_seat(declarer)
        dummy = PARTNER[declarer]
    else:
        leader = None
        dummy = None

    lines = []
    def mark(d):
        flags = []
        if d == dealer:
            flags.append('发')
        if d == declarer:
            flags.append('庄')
        if d == dummy:
            flags.append('明')
        if d == leader:
            flags.append('首')
        return ''.join(flags) if flags else '  '

    lines.append('          ♠            ♥            ♦            ♣')
    for pos, d in [('北', 'N'), ('西', 'W'), ('东', 'E'), ('南', 'S')]:
        h = hands[d]
        if d == 'N':
            lines.append(
                f"  {mark('N')}  {render_hand_suit(h,'S'):12} {render_hand_suit(h,'H'):12} {render_hand_suit(h,'D'):12} {render_hand_suit(h,'C')}"
            )
        elif d == 'W':
            lines.append(
                f"  {mark('W')}  {render_hand_suit(h,'S'):12} {render_hand_suit(h,'H'):12} {render_hand_suit(h,'D'):12} {render_hand_suit(h,'C')}"
            )
        elif d == 'E':
            lines.append(
                f"  {mark('E')}  {render_hand_suit(h,'S'):12} {render_hand_suit(h,'H'):12} {render_hand_suit(h,'D'):12} {render_hand_suit(h,'C')}"
            )
        elif d == 'S':
            lines.append(
                f"  {mark('S')}  {render_hand_suit(h,'S'):12} {render_hand_suit(h,'H'):12} {render_hand_suit(h,'D'):12} {render_hand_suit(h,'C')}"
            )

    legend = f"标记: 发=发牌人  庄=庄家  明=明手  首=首攻  (发牌人 {dealer})"
    if declarer:
        legend += f"  | 庄家 {declarer}  明手 {dummy}  首攻 {leader}"
    lines.append(legend)
    return '\n'.join(lines)


def count_hcp(hand):
    p = 0
    for suit in 'SHDC':
        for r in (hand.get(suit) or ''):
            if r == 'A': p += 4
            elif r == 'K': p += 3
            elif r == 'Q': p += 2
            elif r == 'J': p += 1
    return p


def calc_declarer_from_board(board_info):
    dealer = board_info['dealer']
    hands = board_info['deal']['hands']
    hcps = {}
    for d in DIRS:
        hcps[d] = count_hcp(hands[d]) + (0.5 if d == dealer else 0)
    ns = hcps['N'] + hcps['S']
    ew = hcps['E'] + hcps['W']
    if ns >= ew:
        pair = ('N', 'S')
    else:
        pair = ('E', 'W')
    d0, d1 = pair
    declarer = d0 if hcps[d0] >= hcps[d1] else d1
    dummy = PARTNER[declarer]
    dummy_shape = [len(hands[dummy].get(s, '')) for s in 'SHDC']
    return declarer, hcps, dummy_shape


def build_board_table_data(pbn_path):
    boards = parse_pbn_file(pbn_path)
    rows = []
    for bn in sorted(boards.keys()):
        board_info = boards[bn]
        declarer, hcps, dummy_shape = calc_declarer_from_board(board_info)
        rows.append({
            'board_num': bn,
            'dealer': board_info['dealer'],
            'declarer': declarer,
            'hcp': {d: int(hcps[d]) for d in DIRS},
            'dummy_shape': dummy_shape,
        })
    return rows


_BOARD_XLSX_ODD_FILL = PatternFill(start_color='FFCC99FF', end_color='FFCC99FF', fill_type='solid')
_BOARD_XLSX_EVEN_FILL = PatternFill(start_color='FF99CCFF', end_color='FF99CCFF', fill_type='solid')
_BOARD_XLSX_FONT = Font(name='宋体', size=28, bold=True)
_BOARD_XLSX_ALIGN = Alignment(horizontal='center', vertical='center')
_BOARD_XLSX_BORDER = Border(
    left=Side(style='thin', color='000000'),
    right=Side(style='thin', color='000000'),
    top=Side(style='thin', color='000000'),
    bottom=Side(style='thin', color='000000'),
)
_BOARD_XLSX_COL_WIDTH = 13.0
_BOARD_XLSX_ROW_HEIGHT_H1 = 35.25
_BOARD_XLSX_ROW_HEIGHT_H2 = 40.5
_BOARD_XLSX_ROW_HEIGHT_DATA = 35.25


def write_board_table_excel(pbn_path, output_path):
    rows = build_board_table_data(pbn_path)

    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet'

    ws.merge_cells('A1:A2')
    ws.merge_cells('B1:E1')
    ws.merge_cells('F1:I1')
    ws.merge_cells('J1:J2')

    headers_r1 = ['牌号', '大牌点', None, None, None, '明手牌型', None, None, None, '庄家']
    headers_r2 = [None, 'N', 'E', 'S', 'W', 'S♠', 'H♥', 'D♦', 'C♣', None]

    for c, val in enumerate(headers_r1, 1):
        if val is not None:
            cell = ws.cell(row=1, column=c, value=val)
            cell.font = _BOARD_XLSX_FONT
            cell.alignment = _BOARD_XLSX_ALIGN
            cell.border = _BOARD_XLSX_BORDER
    for c, val in enumerate(headers_r2, 1):
        if val is not None:
            cell = ws.cell(row=2, column=c, value=val)
            cell.font = _BOARD_XLSX_FONT
            cell.alignment = _BOARD_XLSX_ALIGN
            cell.border = _BOARD_XLSX_BORDER

    for i, row in enumerate(rows):
        r = i + 3
        fill = _BOARD_XLSX_ODD_FILL if i % 2 == 0 else _BOARD_XLSX_EVEN_FILL

        values = [
            row['board_num'],
            row['hcp']['N'],
            row['hcp']['E'],
            row['hcp']['S'],
            row['hcp']['W'],
            row['dummy_shape'][0],
            row['dummy_shape'][1],
            row['dummy_shape'][2],
            row['dummy_shape'][3],
            row['declarer'],
        ]
        for c, val in enumerate(values, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.font = _BOARD_XLSX_FONT
            cell.alignment = _BOARD_XLSX_ALIGN
            cell.fill = fill
            cell.border = _BOARD_XLSX_BORDER

    for col_letter in [get_column_letter(c) for c in range(1, 11)]:
        ws.column_dimensions[col_letter].width = _BOARD_XLSX_COL_WIDTH
    ws.row_dimensions[1].height = _BOARD_XLSX_ROW_HEIGHT_H1
    ws.row_dimensions[2].height = _BOARD_XLSX_ROW_HEIGHT_H2
    for r in range(3, 3 + len(rows)):
        ws.row_dimensions[r].height = _BOARD_XLSX_ROW_HEIGHT_DATA

    wb.save(output_path)
    return rows


def find_dealer_mismatches(boards):
    """检查 boards 中每副牌的发牌人是否符合迷你桥牌默认规则
    （牌1=N, 牌2=E, 牌3=S, 牌4=W, 循环）。
    返回列表：[(board_num, actual_dealer, expected_dealer), ...]。
    全部符合时返回空列表。"""
    mismatches = []
    for bn in sorted(boards.keys()):
        board_info = boards[bn]
        actual = board_info.get('dealer')
        expected = DIRS[(bn - 1) % 4]
        if actual != expected:
            mismatches.append((bn, actual, expected))
    return mismatches


def rotate_board_to_default(board_info, expected_dealer=None):
    """旋转单副牌的四家手牌，使发牌人符合默认位置。
    board_info = {
        'dealer': ...,   # 顶层发牌人
        'deal': {
            'dealer': ...,   # Deal 字符串里的发牌人
            'hands': {'N': {...}, 'E': {...}, ...}
        }
    }
    旋转后直接原地修改 board_info。
    传入 expected_dealer 时用它，不传则按 board_num 推导。"""
    old_dealer = board_info.get('dealer')
    if not old_dealer or old_dealer not in DIRS:
        return board_info

    if expected_dealer is None:
        bn = board_info.get('board_num', 1)
        expected_dealer = DIRS[(bn - 1) % 4]

    if old_dealer == expected_dealer:
        return board_info

    actual_idx = DIRS.index(old_dealer)
    expected_idx = DIRS.index(expected_dealer)
    rotation = (expected_idx - actual_idx) % 4

    old_hands = board_info['deal']['hands']
    new_hands = {}
    for i, d in enumerate(DIRS):
        new_hands[DIRS[(i + rotation) % 4]] = old_hands[d]

    board_info['dealer'] = expected_dealer
    board_info['deal']['dealer'] = expected_dealer
    board_info['deal']['hands'] = new_hands

    return board_info


def rotate_boards_to_default(boards):
    """旋转所有不符合默认发牌人位置的牌例。直接原地修改 boards。
    返回实际旋转了的牌数量。"""
    rotated = 0
    for bn in sorted(boards.keys()):
        board_info = boards[bn]
        old_dealer = board_info.get('dealer')
        expected = DIRS[(bn - 1) % 4]
        if old_dealer != expected:
            rotate_board_to_default(board_info, expected_dealer=expected)
            rotated += 1
    return rotated


def find_alignment_issues(boards):
    """检查两类对齐问题。
    返回字典: {
        'dealer': [(board_num, actual, expected), ...],
        'declarer': [(board_num, dealer, computed_declarer), ...],
    }"""
    dealer_issues = []
    declarer_issues = []
    for bn in sorted(boards.keys()):
        info = boards[bn]
        dealer = info.get('dealer')
        expected_dealer = DIRS[(bn - 1) % 4]
        if dealer != expected_dealer:
            dealer_issues.append((bn, dealer, expected_dealer))
        decl, _, _ = calc_declarer_from_board(info)
        if dealer and decl != dealer:
            declarer_issues.append((bn, dealer, decl))
    return {'dealer': dealer_issues, 'declarer': declarer_issues}


def _rotate_hands_only(board_info, rotation_step):
    """只旋转四家手牌的方位标签，Dealer 保持不变。
    rotation_step: 顺时针旋转几步让计算 Declarer 落到 Dealer 位置。"""
    old_hands = board_info['deal']['hands']
    new_hands = {}
    for d in DIRS:
        src_idx = (DIRS.index(d) - rotation_step) % 4
        new_hands[d] = old_hands[DIRS[src_idx]]
    board_info['deal']['hands'] = new_hands
    return board_info


def fix_board_alignment(board_info):
    """两阶段对齐单副牌：
    阶段 1: 旋转让 Dealer = 默认位置 (1=N, 2=E, 3=S, 4=W ...)
    阶段 2: Dealer 固定，旋转 hands 让 calc_declarer == Dealer
    返回 (dealer_fixed: bool, declarer_fixed: bool)。"""
    dealer_fixed = False
    declarer_fixed = False
    bn = board_info.get('board_num', 1)
    expected_dealer = DIRS[(bn - 1) % 4]

    old_dealer = board_info.get('dealer')
    if old_dealer and old_dealer != expected_dealer:
        rotate_board_to_default(board_info, expected_dealer=expected_dealer)
        dealer_fixed = True

    dealer = board_info.get('dealer')
    decl, _, _ = calc_declarer_from_board(board_info)
    if decl != dealer:
        rotation_step = (DIRS.index(dealer) - DIRS.index(decl)) % 4
        _rotate_hands_only(board_info, rotation_step)
        declarer_fixed = True

    return dealer_fixed, declarer_fixed


def fix_boards_alignment(boards):
    """批量对齐所有牌。直接原地修改 boards。
    返回 (dealer_count, declarer_count) — 两阶段分别修了多少副。"""
    d_total = 0
    c_total = 0
    for bn in sorted(boards.keys()):
        d, c = fix_board_alignment(boards[bn])
        if d: d_total += 1
        if c: c_total += 1
    return d_total, c_total


def write_boards_to_pbn(boards, path):
    """把旋转后的 boards 写回 PBN 文件。保留原文件所有元数据、BidRecord、
    PlayRecord 等非 Board 内容，只定点替换每副牌的 [Dealer "..."] 和 [Deal "..."] 行。"""
    with open(path, 'r', encoding='utf-8', errors='replace') as f:
        all_lines = f.readlines()

    board_starts = []
    for i, line in enumerate(all_lines):
        m = re.match(r'\[Board\s+"(\d+)"\]', line.strip())
        if m:
            board_starts.append((i, int(m.group(1))))

    replace_map = {}
    for idx, (block_start, bn) in enumerate(board_starts):
        block_end = board_starts[idx + 1][0] if idx + 1 < len(board_starts) else len(all_lines)
        if bn not in boards:
            continue
        info = boards[bn]
        new_dealer = info.get('dealer') or info.get('deal', {}).get('dealer')
        new_hands = info.get('deal', {}).get('hands', {})
        if not new_dealer or not new_hands:
            continue

        new_dealer_line = '[Dealer "%s"]\n' % new_dealer
        hands_order = [new_dealer]
        cur = new_dealer
        for _ in range(3):
            cur = next_seat(cur)
            hands_order.append(cur)
        def hand_str(d):
            h = new_hands.get(d, {})
            return '.'.join(h.get(s, '') or '' for s in 'SHDC')
        deal_parts = [hand_str(d) for d in hands_order]
        new_deal_line = '[Deal "%s:%s"]\n' % (new_dealer, ' '.join(deal_parts))

        dealer_replaced = False
        deal_replaced = False
        for j in range(block_start + 1, block_end):
            stripped = all_lines[j].strip()
            m_deal = re.match(r'\[Deal\s+"(.+?)"\]', stripped)
            if m_deal and not deal_replaced:
                all_lines[j] = new_deal_line
                deal_replaced = True
                continue
            m_dealer = re.match(r'\[Dealer\s+"([NESW])"\]', stripped)
            if m_dealer and not dealer_replaced:
                all_lines[j] = new_dealer_line
                dealer_replaced = True
                continue

        if not dealer_replaced:
            for j in range(block_start + 1, block_end):
                stripped = all_lines[j].strip()
                if re.match(r'\[(West|North|East|South|Dealer)\s+', stripped):
                    all_lines.insert(j, new_dealer_line)
                    dealer_replaced = True
                    block_end += 1
                    break
            if not dealer_replaced:
                all_lines.insert(block_start + 1, new_dealer_line)
        if not deal_replaced:
            for j in range(block_start + 1, block_end):
                stripped = all_lines[j].strip()
                if re.match(r'\[(Scoring|Declarer|Contract|Result)\s+', stripped):
                    all_lines.insert(j, new_deal_line)
                    deal_replaced = True
                    block_end += 1
                    break
            if not deal_replaced:
                all_lines.insert(block_start + 2, new_deal_line)

    with open(path, 'w', encoding='utf-8', newline='') as f:
        f.writelines(all_lines)