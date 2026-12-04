import os
import re


SUIT_SYMBOLS = {'S': '♠', 'H': '♥', 'D': '♦', 'C': '♣'}
DIRS = ['N', 'E', 'S', 'W']
PARTNER = {'N': 'S', 'S': 'N', 'E': 'W', 'W': 'E'}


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
    """从 'DK'、'ST' 里提取点数字符 (2-9, T, J, Q, K, A)。"""
    if not card:
        return None
    card = card.strip().upper()
    if len(card) >= 2 and card[0] in 'SHDC':
        return card[1:]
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