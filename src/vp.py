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


def guess_settle_boards(ns_imp, ew_imp, ns_vp_orig, ew_vp_orig, done_boards=None, max_boards=12):
    """
    Reverse-lookup: given NS/EW adjusted IMPs and original VP values,
    find the settle_boards that best matches (each side looks up its own IMP independently).

    优化（利用 VP 单调性）：
      - 同 IMP 下，b 越大 → winner_vp 越接近 10（单调收敛）
      - 误差 |vp(b) - target| 关于 b 先降后升（单谷），一旦 err > prev_err 即可停止
      - 搜索起点取 done_boards（结算副数 >= 完成副数），减少无效 b
      - done_boards 为 None 或 0 时默认从 1 开始

    Returns best_match_boards, or 4 as fallback if no good match.
    """
    start = done_boards if done_boards and done_boards > 0 else 1
    best_b, best_err = 4, 999.0
    prev_err = None
    for b in range(start, max_boards + 1):
        ns_v, _ = calc_vp(ns_imp, b)
        ew_v, _ = calc_vp(ew_imp, b)
        err = abs(ns_v - ns_vp_orig) + abs(ew_v - ew_vp_orig)
        if err < best_err:
            best_err = err
            best_b = b
        if prev_err is not None and err > prev_err and best_b < b:
            break
        prev_err = err
    return best_b