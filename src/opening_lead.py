RANK_ORDER = 'AKQJT98765432'
HONORS = set('AKQJT')

RULES = {
    'NT_OPTION_3': '02',   # 01(攻单张大牌) / 02(攻连续段第二大)
    'NT_OPTION_5': '5a',   # 5a(长四) / 5b(长二四) / 5c(长三五)
    'TRUMP_OPTION_4': '02',# 01 / 02
    'TRUMP_OPTION_5': '5a',# 5a(长三五) / 5b(长四) / 5c(长二四)
}

RULES_DEFAULTS = dict(RULES)


def set_rules(**kwargs):
    for key, val in kwargs.items():
        if key in RULES:
            RULES[key] = val


def reset_rules():
    RULES.update(RULES_DEFAULTS)


def load_rules_from_config(cfg):
    RULES['NT_OPTION_3'] = cfg.get('nt_option_3', RULES_DEFAULTS['NT_OPTION_3'])
    RULES['NT_OPTION_5'] = cfg.get('nt_option_5', RULES_DEFAULTS['NT_OPTION_5'])
    RULES['TRUMP_OPTION_4'] = cfg.get('trump_option_4', RULES_DEFAULTS['TRUMP_OPTION_4'])
    RULES['TRUMP_OPTION_5'] = cfg.get('trump_option_5', RULES_DEFAULTS['TRUMP_OPTION_5'])


def _rank_value(ch):
    return RANK_ORDER.index(ch)


def _suit_descending(suit_str):
    s = suit_str.upper().replace('10', 'T')
    ranks = []
    for ch in s:
        if ch in RANK_ORDER:
            ranks.append(ch)
    ranks.sort(key=_rank_value)
    return ranks


def _are_adjacent(a, b):
    return abs(_rank_value(a) - _rank_value(b)) == 1


def _rank_gap(a, b):
    return abs(_rank_value(a) - _rank_value(b))


def recommend_lead(suit_str, contract_suit, lead_suit=None):
    """给定某门花色（降序字符串如 'KT976'）和定约将牌（'NT'=无将，'C'/'D'/'H'/'S'=有将），
    以及实际首攻花色，返回该花色下推荐首攻的那张牌（单个字符，如 '9'）；返回 None 表示规则无法确定。

    contract_suit: 'NT' 或 'C'/'D'/'H'/'S'
    lead_suit: 实际首攻花色。如果是有将且 lead_suit == contract_suit，返回 None（将牌随意）。"""
    ranks = _suit_descending(suit_str)
    if not ranks:
        return None

    if contract_suit != 'NT' and lead_suit and lead_suit.upper() == contract_suit:
        return None

    if contract_suit == 'NT':
        return _recommend_nt(ranks)
    else:
        return _recommend_trump(ranks)


def _first_honor_idx(ranks):
    for i, r in enumerate(ranks):
        if r in HONORS:
            return i
    return None


def _recommend_nt(ranks):
    n = len(ranks)

    # 规则1：连接张 ≥3 → 攻最大
    if n >= 3:
        fh = _first_honor_idx(ranks)
        if fh is not None:
            run_len = 1
            while fh + run_len < n and _are_adjacent(ranks[fh + run_len - 1], ranks[fh + run_len]):
                run_len += 1
            if run_len >= 3:
                return ranks[fh]

    # 规则2：大牌带领四连张缺第三大 → 攻最大（如 KQT、QJ9）
    if n >= 3:
        fh = _first_honor_idx(ranks)
        if fh is not None and fh + 2 < n:
            r0, r1, r2 = ranks[fh], ranks[fh + 1], ranks[fh + 2]
            if r0 in HONORS and _are_adjacent(r0, r1) and _rank_gap(r1, r2) == 2:
                return r0

    # 规则3：01/02 规则
    if RULES['NT_OPTION_3'] == '02':
        # 单张大牌(r0) + 隔≥2 + 大牌带领连接张(r1大牌, r1-r2相邻) → 攻连接段第二张(r2)
        if n >= 3:
            fh = _first_honor_idx(ranks)
            if fh == 0 and ranks[0] in HONORS and ranks[1] in HONORS:
                r0, r1, r2 = ranks[0], ranks[1], ranks[2]
                if _rank_gap(r0, r1) >= 2 and _are_adjacent(r1, r2):
                    return r2
    else:
        # 01：单张大牌(r0) + 隔≥2 + 大牌带领连接张 → 攻连接段大牌领头(r1)
        if n >= 3:
            fh = _first_honor_idx(ranks)
            if fh == 0 and ranks[0] in HONORS and ranks[1] in HONORS:
                r0, r1, r2 = ranks[0], ranks[1], ranks[2]
                if _rank_gap(r0, r1) >= 2 and _are_adjacent(r1, r2):
                    return r1

    # 规则4：两连张 + 1小牌 → 攻最大（如 KQ5→K）
    if n == 3:
        fh = _first_honor_idx(ranks)
        if fh is not None:
            run_len = 1
            while fh + run_len < n and _are_adjacent(ranks[fh + run_len - 1], ranks[fh + run_len]):
                run_len += 1
            if run_len == 2 and fh == 0:
                return ranks[0]

    # 规则5a/5b/5c：长四/长二四/长三五
    if RULES['NT_OPTION_5'] == '5a':
        # 长四
        if n >= 4:
            return ranks[3]
    elif RULES['NT_OPTION_5'] == '5b':
        # 长二四：有大牌攻r3(长四)，没大牌攻r1(长二)
        if n >= 4:
            fh = _first_honor_idx(ranks)
            if fh is not None:
                return ranks[3]
            return ranks[1]
    else:
        # 5c 长三五：奇数张出最小，偶数张出第三大
        if n >= 3:
            if n % 2 == 1:
                return ranks[-1]
            else:
                return ranks[2]

    # 规则6：大牌带两张 → 攻最小（如 AQT→T, AJ8→8）
    if n == 3:
        fh = _first_honor_idx(ranks)
        if fh is not None and fh == 0:
            run_len = 1
            while fh + run_len < n and _are_adjacent(ranks[fh + run_len - 1], ranks[fh + run_len]):
                run_len += 1
            if run_len == 1:
                return ranks[2]

    # 规则7：三张小牌 → 攻第二大
    if n == 3:
        fh = _first_honor_idx(ranks)
        if fh is None:
            return ranks[1]

    # 规则8：双张 → 攻大
    if n == 2:
        return ranks[0]

    # 规则9：单张 → 攻唯一
    if n == 1:
        return ranks[0]

    return None


def _recommend_trump(ranks):
    n = len(ranks)

    # 规则1：单张 → 攻唯一
    if n == 1:
        return ranks[0]

    # 规则2：有 A 出 A
    if 'A' in ranks:
        return 'A'

    # 规则3：连接张 ≥2 → 攻最大
    fh = _first_honor_idx(ranks)
    if fh is not None:
        run_len = 1
        while fh + run_len < n and _are_adjacent(ranks[fh + run_len - 1], ranks[fh + run_len]):
            run_len += 1
        if run_len >= 2:
            return ranks[fh]

    # 规则4：01/02 规则
    if RULES['TRUMP_OPTION_4'] == '02':
        if n >= 3:
            if fh == 0 and ranks[0] in HONORS and ranks[1] in HONORS:
                r0, r1, r2 = ranks[0], ranks[1], ranks[2]
                if _rank_gap(r0, r1) >= 2 and _are_adjacent(r1, r2):
                    return r2
    else:
        if n >= 3:
            if fh == 0 and ranks[0] in HONORS and ranks[1] in HONORS:
                r0, r1, r2 = ranks[0], ranks[1], ranks[2]
                if _rank_gap(r0, r1) >= 2 and _are_adjacent(r1, r2):
                    return r1

    # 规则5：长三五/长四/长二四
    if RULES['TRUMP_OPTION_5'] == '5a':
        # 长三五：奇数张出最小，偶数张出第三大
        if n >= 3:
            if n % 2 == 1:
                return ranks[-1]
            else:
                return ranks[2]
    elif RULES['TRUMP_OPTION_5'] == '5b':
        # 长四
        if n >= 4:
            return ranks[3]
        if n == 3:
            return ranks[-1]
    else:
        # 5c 长二四：有大牌攻r3(长四)，没大牌攻r1(长二)
        if n >= 4:
            fh = _first_honor_idx(ranks)
            if fh is not None:
                return ranks[3]
            return ranks[1]
        if n == 3:
            if fh is not None:
                return ranks[fh]
            return ranks[2]

    # 双张 → 攻大
    if n == 2:
        return ranks[0]

    return None


def check_lead(hand_suits, contract_suit, lead_card):
    suit = lead_card[0].upper()
    rank = lead_card[1:].upper().replace('10', 'T')

    suit_str = hand_suits.get(suit, '')
    if not suit_str:
        return ('err', None)

    recommended = recommend_lead(suit_str, contract_suit, suit)

    if recommended is None:
        return ('ok', None)

    if rank == recommended:
        return ('ok', recommended)
    else:
        return ('err', recommended)