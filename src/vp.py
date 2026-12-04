import math

GOLDEN_RATIO = (math.sqrt(5) - 1) / 2.0


def calc_vp(imp_diff, boards):
    """
    WBF 2012 new continuous VP formula (20-point scale, matches CCBA table).
    B = 15 * sqrt(boards), tau = golden ratio.

    imp_diff: signed IMP difference (positive = NS won)
    boards: number of boards used for VP calculation (settle_boards)

    Returns (ns_vp, ew_vp) where ns_vp + ew_vp = 20.
    """
    if boards <= 0:
        return 10.0, 10.0
    tau = GOLDEN_RATIO
    B = 15.0 * math.sqrt(boards)
    M = abs(imp_diff)
    ratio = 3.0 * M / B
    if ratio > 700:
        winner_vp = 20.0
    else:
        winner_vp = 10.0 + 10.0 * (1.0 - tau ** ratio) / (1.0 - tau ** 3.0)
    winner_vp = max(0.0, min(20.0, winner_vp))
    loser_vp = 20.0 - winner_vp
    if imp_diff >= 0:
        return round(winner_vp, 2), round(loser_vp, 2)
    else:
        return round(loser_vp, 2), round(winner_vp, 2)


def guess_settle_boards(ns_imp, ew_imp, ns_vp_orig, ew_vp_orig, max_boards=12):
    """
    Reverse-lookup: given NS/EW adjusted IMPs and original VP values,
    find the settle_boards that best matches (each side looks up its own IMP independently).

    Returns best_match_boards, or 4 as fallback if no good match.
    """
    best_b, best_err = 4, 999.0
    for b in range(1, max_boards + 1):
        ns_v, _ = calc_vp(ns_imp, b)
        ew_v, _ = calc_vp(ew_imp, b)
        err = abs(ns_v - ns_vp_orig) + abs(ew_v - ew_vp_orig)
        if err < best_err:
            best_err = err
            best_b = b
    return best_b