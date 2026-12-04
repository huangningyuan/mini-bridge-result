import re


SUIT_ORDER = {'C': 0, 'D': 1, 'H': 2, 'S': 3, 'NT': 4}
SUIT_NAME = {0: 'C', 1: 'D', 2: 'H', 3: 'S', 4: 'NT'}


def parse_contract(contract_str):
    """Parse a contract string like '4H', '3NT', '1C' into (level, suit)."""
    s = contract_str.strip().upper()
    if s == '':
        raise ValueError("Empty contract")
    m = re.match(r'^([1-7])(C|D|H|S|NT)$', s)
    if not m:
        raise ValueError("Invalid contract: %s" % contract_str)
    level = int(m.group(1))
    suit = m.group(2)
    return level, suit


def parse_result(result_str):
    """Parse a result string like '+2', '-1', '=' into integer tricks gained/lost relative to contract."""
    s = result_str.strip()
    if s == '=':
        return 0
    m = re.match(r'^([+-])(\d+)$', s)
    if not m:
        raise ValueError("Invalid result: %s" % result_str)
    sign = 1 if m.group(1) == '+' else -1
    return sign * int(m.group(2))


def parse_declarer_result(text):
    """Parse something like 'N4H+2' or just 'N4H' or '4H+2' into (declarer, level, suit, trick_diff).
    trick_diff returns None if not present."""
    s = text.strip().upper()
    m = re.match(r'^([NESW])?\s*([1-7])(C|D|H|S|NT)\s*([+-]\d+|=)?$', s)
    if not m:
        raise ValueError("Cannot parse: %s" % text)
    declarer = m.group(1)
    level = int(m.group(2))
    suit = m.group(3)
    trick_diff = None
    if m.group(4):
        trick_diff = parse_result(m.group(4))
    return declarer, level, suit, trick_diff


def is_makeable(level, suit, trick_diff):
    """Return True if the contract made (trick_diff >= 0 means made or overtricks)."""
    return trick_diff >= 0


def base_trick_score(level, suit):
    """Base trick score for making the contract. Undoubled, no redouble, both non-vul."""
    if suit == 'NT':
        return 40 + 30 * (level - 1)
    low = suit in ('C', 'D')
    return 20 * level if low else 30 * level


def is_partscore(level, suit):
    """Is this a partscore (non-game) contract?"""
    if suit == 'NT':
        return level < 3
    if suit in ('H', 'S'):
        return level < 4
    return level < 5


def is_small_slam(level):
    return level == 6


def is_grand_slam(level):
    return level == 7


def is_game(level, suit):
    return not is_partscore(level, suit) and not is_small_slam(level) and not is_grand_slam(level)


def calc_score(level, suit, trick_diff):
    """
    Calculate standard score from North/South perspective (both non-vul, no double/redouble).
    Positive = North/South get the score, negative = East/West get it.
    trick_diff = 0 means exactly made; positive = overtricks; negative = undertricks.
    """
    if trick_diff >= 0:
        score = base_trick_score(level, suit)
        if trick_diff > 0:
            if suit in ('C', 'D'):
                score += 20 * trick_diff
            else:
                score += 30 * trick_diff
        if is_partscore(level, suit):
            score += 50
        elif is_small_slam(level):
            score += 500 + 300
        elif is_grand_slam(level):
            score += 1000 + 300
        else:
            score += 300
        return score
    else:
        score = 50 * trick_diff
        return score


def score_to_trick_diff(level, suit, target_ns_score, declarer):
    """
    Given contract (level, suit), NS-perspective score, and declarer seat,
    return the trick_diff that would produce exactly that score.
    Returns None if no unique solution found.
    """
    ns_sign = 1 if declarer in ('N', 'S') else -1
    results = []
    for td in range(-level, 14 - level):
        s = calc_score(level, suit, td)
        if s * ns_sign == target_ns_score:
            results.append(td)
    if len(results) == 1:
        return results[0]
    return None


def format_result_string(declarer, level, suit, trick_diff):
    """Format contract + trick_diff into display string like 'N3NT-1'."""
    if trick_diff > 0:
        suffix = '+%d' % trick_diff
    elif trick_diff == 0:
        suffix = '='
    else:
        suffix = '%d' % trick_diff
    return '%s%d%s%s' % (declarer, level, suit, suffix)


def calc_imp(points_diff):
    """Convert point difference to IMP. points_diff is signed (positive = NS ahead).
    IMP is also signed."""
    abs_diff = abs(points_diff)
    imp = _IMP_TABLE[min(abs_diff, 4000)]
    return imp if points_diff >= 0 else -imp


_IMP_TABLE = {}
_IMP_TABLE_RANGES = [
    (0, 0), (20, 1), (50, 2), (90, 3), (130, 4),
    (170, 5), (220, 6), (270, 7), (320, 8), (370, 9),
    (430, 10), (500, 11), (600, 12), (750, 13), (900, 14),
    (1100, 15), (1300, 16), (1700, 17), (1750, 18), (2000, 19),
    (2250, 20), (2500, 21), (3000, 22), (3500, 23), (4000, 24),
]
for _limit, _val in _IMP_TABLE_RANGES:
    _IMP_TABLE[_limit] = _val
for _i in range(1, 4001):
    if _i not in _IMP_TABLE:
        for _limit, _val in reversed(_IMP_TABLE_RANGES):
            if _limit <= _i:
                _IMP_TABLE[_i] = _val
                break