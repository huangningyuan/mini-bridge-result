import os
import re
import tkinter as tk
from tkinter import ttk, messagebox

import openpyxl
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side

from rotation import simulate_rotation
from .formats import (
    BOARD_FONT_SIZE, GRADE_FONT_SIZE, BOARD_COL_WIDTHS, GRADE_COL_WIDTHS,
    PARTNER, declarer_by_board, lead_seat,
)

from .result_parser import (
    _extract_table_nums, _extract_penalty_scores,
    _normalize_old_penalties, parse_result_string,
)
from .match_io import load_match_data

from .contract import calc_score, calc_imp
from .project import get_match_path, load_project_config
from .vp import calc_vp
from .gui_dialogs import (
    BatchStandardDialog, TableRosterDialog, BoardEntryDialog,
    SeatingAutoDialog,
)

class MatchEditorWindow(tk.Toplevel):
    def __init__(self, parent, project_dir, match_number):
        super().__init__(parent)
        self.transient(parent)
        self.title('比赛 %d - 成绩录入' % match_number)
        self.geometry('1100x750')
        self.transient(parent)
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
        self.pbn_path = None
        stored_pbn = self.data.get('pbn_path', '') if self.data else ''
        if stored_pbn and os.path.isfile(stored_pbn):
            self.pbn_path = stored_pbn
        else:
            auto = pbn.pbn_path_for_match(project_dir, match_number)
            if auto:
                self.pbn_path = auto
        self.pbn_boards = pbn.parse_pbn_file(self.pbn_path) if self.pbn_path else {}

        for bn in range(1, self.boards_count + 1):
            board_data = self.data['boards'].setdefault(bn, {})
            if not board_data.get('std_contract_raw') and not board_data.get('std_contract_full'):
                board_data['std_contract_raw'] = declarer_by_board(bn)

        self.active_partners = self._load_active_partners()

        self._build_ui()

        if self.pbn_path and not self.boards_count:
            self._gen_board_table()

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

    def _is_three_table(self, tn):
        if tn - 1 >= len(self.data['tables']):
            return False
        t = self.data['tables'][tn - 1]
        return sum(1 for k in ('north', 'south', 'east', 'west') if str(t.get(k, '') or '').strip()) == 3

    def _rebuild_bad_hand_penalties(self):
        bad_hand = {}
        for bn in range(1, self.boards_count + 1):
            board_info = self.data['boards'].get(bn, {})
            table_rows = board_info.get('table_rows', {})
            for tn, row in table_rows.items():
                if row.get('lead_ok') == 'bad_hand' and not self._is_three_table(tn):
                    bad_hand.setdefault(tn, []).append(bn)
        result = []
        for tn, boards in sorted(bad_hand.items()):
            boards_str = '/'.join(str(b) for b in sorted(boards))
            n = len(boards)
            result.append('第%d桌第%s副首引牌张不在首攻人手中，NS%d EW%d' % (tn, boards_str, -n, -n))
        return result

    def _sync_penalties(self):
        manual = [p for p in self.data.get('penalties', [])
                  if '首引牌张不在首攻人手中' not in p]
        manual_set = set(manual)
        merged = self._rebuild_bad_hand_penalties()
        self.data['penalties'] = merged + [p for p in manual if p not in merged]

    def _auto_detect_bad_hand(self):
        from .pbn_reader import is_lead_out_of_hand
        old_bh = set()
        for p in self.data.get('penalties', []):
            if '首引牌张不在首攻人手中' in p:
                m = re.findall(r'第(\d+)桌第(\S+?)副', p)
                if m:
                    for tn, boards_str in m:
                        for bn_str in boards_str.split('/'):
                            try:
                                old_bh.add((int(bn_str), int(tn)))
                            except ValueError:
                                pass

        current_bh = set()
        for bn in range(1, self.boards_count + 1):
            board_info = self.data['boards'].get(bn, {})
            pbn_board = self.pbn_boards.get(bn)
            table_rows = board_info.get('table_rows', {})
            for tn, row in table_rows.items():
                if row.get('skip'):
                    continue
                lok = row.get('lead_ok')
                lead = row.get('lead', '') or ''
                ci = row.get('contract_input', '') or ''
                decl = ci[0] if ci and ci[0] in 'NESW' else ''
                if not decl or not lead:
                    continue
                is_bh = (lok == 'bad_hand') or (pbn_board and is_lead_out_of_hand(pbn_board, decl, lead))
                if is_bh:
                    row['lead_ok'] = 'bad_hand'
                    current_bh.add((bn, tn))
                elif lok == 'bad_hand':
                    row['lead_ok'] = None

        for bn, tn in old_bh - current_bh:
            board_info = self.data['boards'].get(bn, {})
            row = board_info.get('table_rows', {}).get(tn, {})
            row['lead_ok'] = None

        self._sync_penalties()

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

    def _resolve_seat_names(self, table_info, board_num):
        seat_names = {}
        for _p in ('N', 'E', 'S', 'W'):
            _raw = table_info.get({'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[_p], '') if table_info else ''
            if str(_raw).strip():
                seat_names[_p] = str(_raw).strip()
        is_three = len(seat_names) == 3
        if is_three and table_info:
            _sb = str(table_info.get('start_board', '') or '').strip()
            if _sb.isdigit():
                try:
                    _init = {'N': None, 'E': None, 'S': None, 'W': None}
                    _init.update(seat_names)
                    _rot = simulate_rotation(_init, int(_sb), self.boards_count)
                    for _r in _rot:
                        if _r['board'] == board_num:
                            seat_names = {k: v for k, v in _r.items() if k in ('N', 'E', 'S', 'W') and v}
                            break
                except Exception:
                    pass
        return seat_names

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
            seat_names = {}
        else:
            seat_names = self._resolve_seat_names(table_info, board_num)
        n = seat_names.get('N', '') or ''
        s = seat_names.get('S', '') or ''
        e = seat_names.get('E', '') or ''
        w = seat_names.get('W', '') or ''
        text = '桌%d  北: %s  南: %s  东: %s  西: %s' % (tn, n, s, e, w)
        self._show_row_tooltip(tree, event.x_root, event.y_root, text)

    def _on_table_motion(self, event, table_num):
        tree = event.widget
        row_id = tree.identify_row(event.y)
        if not row_id:
            self._hide_row_tooltip()
            return
        bn = int(row_id)
        table_info = None
        for t in self.data['tables']:
            if t['table_num'] == table_num:
                table_info = t
                break
        if table_info is None:
            table_info = {'north': '', 'south': '', 'east': '', 'west': ''}
            seat_names = {}
        else:
            seat_names = self._resolve_seat_names(table_info, bn)
        n = seat_names.get('N', '') or ''
        s = seat_names.get('S', '') or ''
        e = seat_names.get('E', '') or ''
        w = seat_names.get('W', '') or ''
        text = '桌%d 牌%d  北: %s  南: %s  东: %s  西: %s' % (table_num, bn, n, s, e, w)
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
        col_index = int(col.replace('#', '')) - 1
        col_name = tree['columns'][col_index]
        if col_name not in ('contract', 'lead'):
            return
        tn = int(row_id)

        board_data = self.data['boards'].get(board_num, {})
        row_data = board_data.get('table_rows', {}).get(tn, {})
        cur_contract = row_data.get('contract_input', '') or ''
        cur_lead = row_data.get('lead', '') or ''

        bbox = tree.bbox(row_id, col)
        if not bbox:
            return
        x, y, w, h = bbox

        tlp = tk.Toplevel(self)
        tlp.grab_set()
        self._table_edit_entry = tlp

        self._build_combined_row_editor(
            tlp, x + tree.winfo_rootx(), y + tree.winfo_rooty() + h + 2,
            board_num, tn, cur_contract, cur_lead,
            lambda cv, lv: self._apply_board_combined_edit(board_num, tn, cv, lv))

    def _apply_board_contract_edit(self, board_num, table_num, value):
        row_data = self.data['boards'].setdefault(board_num, {}).setdefault('table_rows', {}).setdefault(table_num, {})
        row_data['skip'] = False
        row_data['contract_input'] = value
        row_data['lead'] = row_data.get('lead', '')

        parsed = parse_result_string(value) if value else None
        if parsed:
            pure = parsed['pure_contract']
            std_var = self.standard_input_vars.get(board_num)
            std_text = std_var.get().strip().upper() if std_var else ''
            correct = 0
            if std_text:
                std_contracts = []
                for part in re.split(r'[,/;]', std_text):
                    part = part.strip().upper()
                    if part:
                        p = parse_result_string(part)
                        if p:
                            std_contracts.append(p['pure_contract'])
                correct = 1 if pure in std_contracts else 0
            row_data['contract_correct'] = correct

            if parsed.get('has_result'):
                sign = parsed['sign']
                tricks = parsed['tricks']
                if sign == '+':
                    trick_diff = tricks
                elif sign == '=':
                    trick_diff = 0
                else:
                    trick_diff = -tricks
                s = calc_score(parsed['level'], parsed['suit'], trick_diff)
                if parsed['declarer'] in ('E', 'W'):
                    s = -s
                row_data['actual_score'] = s
                std_score = self.data['boards'].get(board_num, {}).get('std_score')
                if std_score is not None:
                    row_data['score_diff'] = s - std_score
                    row_data['imp'] = calc_imp(row_data['score_diff'])
                else:
                    row_data['score_diff'] = None
                    row_data['imp'] = None
            else:
                row_data['actual_score'] = None
                row_data['score_diff'] = None
                row_data['imp'] = None
        elif value == '':
            row_data['actual_score'] = None
            row_data['score_diff'] = None
            row_data['imp'] = None
            row_data['contract_correct'] = None

        self._refresh_board_tree_row(board_num, table_num)
        self._auto_detect_bad_hand_single(board_num, table_num)
        self._refresh_board_tree_row(board_num, table_num)
        self._refresh_table_tree_row(table_num, board_num)
        self._refresh_grade()

    def _apply_board_combined_edit(self, board_num, table_num, contract_val, lead_val):
        row_data = self.data['boards'].setdefault(board_num, {}).setdefault('table_rows', {}).setdefault(table_num, {})
        row_data['skip'] = False
        row_data['contract_input'] = contract_val or ''
        row_data['lead'] = lead_val or ''

        ci = contract_val or ''
        parsed = parse_result_string(ci) if ci else None
        if parsed:
            pure = parsed['pure_contract']
            std_var = self.standard_input_vars.get(board_num)
            std_text = std_var.get().strip().upper() if std_var else ''
            correct = 0
            if std_text:
                std_contracts = []
                for part in re.split(r'[,/;]', std_text):
                    part = part.strip().upper()
                    if part:
                        p = parse_result_string(part)
                        if p:
                            std_contracts.append(p['pure_contract'])
                correct = 1 if pure in std_contracts else 0
            row_data['contract_correct'] = correct

            if parsed.get('has_result'):
                sign = parsed['sign']
                tricks = parsed['tricks']
                if sign == '+':
                    trick_diff = tricks
                elif sign == '=':
                    trick_diff = 0
                else:
                    trick_diff = -tricks
                s = calc_score(parsed['level'], parsed['suit'], trick_diff)
                if parsed['declarer'] in ('E', 'W'):
                    s = -s
                row_data['actual_score'] = s
                std_score = self.data['boards'].get(board_num, {}).get('std_score')
                if std_score is not None:
                    row_data['score_diff'] = s - std_score
                    row_data['imp'] = calc_imp(row_data['score_diff'])
                else:
                    row_data['score_diff'] = None
                    row_data['imp'] = None
            else:
                row_data['actual_score'] = None
                row_data['score_diff'] = None
                row_data['imp'] = None
        else:
            row_data['actual_score'] = None
            row_data['score_diff'] = None
            row_data['imp'] = None
            row_data['contract_correct'] = None

        self._refresh_board_tree_row(board_num, table_num)
        self._auto_check_lead_ok_single(board_num, table_num)
        self._refresh_board_tree_row(board_num, table_num)
        self._refresh_table_tree_row(table_num, board_num)
        self._refresh_grade()

    def _auto_check_lead_ok_single(self, board_num, table_num):
        from .pbn_reader import is_lead_out_of_hand, lead_seat
        row_data = self.data['boards'].get(board_num, {}).get('table_rows', {}).get(table_num, {})
        lead = row_data.get('lead', '') or ''
        ci = row_data.get('contract_input', '') or ''

        if not lead or not ci or (len(ci.strip()) == 1 and ci.strip() in 'NESW'):
            if row_data.get('lead_ok') in ('bad_hand', 'ok', 'err'):
                row_data['lead_ok'] = None
                self._sync_penalties()
            return

        decl = ci[0] if ci and ci[0] in 'NESW' else ''
        if not decl:
            return

        pbn_board = self.pbn_boards.get(board_num)
        if not pbn_board:
            return

        changed = False
        if is_lead_out_of_hand(pbn_board, decl, lead):
            if row_data.get('lead_ok') != 'bad_hand':
                row_data['lead_ok'] = 'bad_hand'
                changed = True
            if changed:
                self._sync_penalties()
            return

        track_lead = self.cfg.get('track_opening_lead', False) if self.cfg else False
        if not track_lead:
            if row_data.get('lead_ok') == 'bad_hand':
                row_data['lead_ok'] = None
                self._sync_penalties()
            return

        from .opening_lead import check_lead, load_rules_from_config
        from .contract import parse_declarer_result
        load_rules_from_config(self.cfg)
        try:
            _d, _l, suit_char, _t = parse_declarer_result(ci)
        except Exception:
            suit_char = None
        if not suit_char:
            return

        leader = lead_seat(decl)
        leader_hand = pbn_board.get('deal', {}).get('hands', {}).get(leader, {})
        if not leader_hand:
            return

        result, _ = check_lead(leader_hand, suit_char, lead)
        new_val = result if result else 'ok'

        old_val = row_data.get('lead_ok')
        row_data['lead_ok'] = new_val

        if old_val == 'bad_hand':
            self._sync_penalties()

    def _auto_detect_bad_hand_single(self, board_num, table_num):
        row_data = self.data['boards'].get(board_num, {}).get('table_rows', {}).get(table_num, {})
        lead = row_data.get('lead', '') or ''
        ci = row_data.get('contract_input', '') or ''
        decl = ci[0] if ci and ci[0] in 'NESW' else ''
        if not decl or not lead:
            if row_data.get('lead_ok') == 'bad_hand':
                row_data['lead_ok'] = None
            return

        pbn_board = self.pbn_boards.get(board_num)
        if not pbn_board:
            return

        from .pbn_reader import is_lead_out_of_hand
        penalties = self.data.setdefault('penalties', [])
        penalty_line = '第%d桌第%d副首引牌张不在首攻人手中，NS-1 EW-1' % (table_num, board_num)

        if is_lead_out_of_hand(pbn_board, decl, lead):
            row_data['lead_ok'] = 'bad_hand'
            if penalty_line not in penalties:
                penalties.append(penalty_line)
        elif row_data.get('lead_ok') == 'bad_hand':
            row_data['lead_ok'] = None
            if penalty_line in penalties:
                penalties.remove(penalty_line)

    def _on_board_click_lead_ok(self, event, board_num):
        sel_info = self._board_trees.get(board_num)
        if not sel_info:
            return 'break'
        tree = sel_info['tree']
        row_id = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not row_id or not col:
            return 'break'
        col_index = int(col.replace('#', '')) - 1
        col_name = tree['columns'][col_index]
        if col_name != 'lead_ok':
            return 'break'
        tn = int(row_id)

        def on_pick(lok):
            self.data['boards'].setdefault(board_num, {}).setdefault('table_rows', {}).setdefault(tn, {})['lead_ok'] = lok
            self._sync_penalties()
            self._grade_manual_penalty_adj = self._parse_manual_penalties()
            self._refresh_board_tree_row(board_num, tn)
            if tn in self._table_trees:
                self._refresh_table_tree_row(tn, board_num)
            self._init_penalty_tree()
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
        col_name = self._col_name(tree, col)
        if col_name != 'lead_ok':
            return 'break'
        bn = int(row_id)

        def on_pick(lok):
            self.data['boards'].setdefault(bn, {}).setdefault('table_rows', {}).setdefault(table_num, {})['lead_ok'] = lok
            self._sync_penalties()
            self._grade_manual_penalty_adj = self._parse_manual_penalties()
            self._refresh_table_tree_row(table_num, bn)
            if bn in self._board_trees:
                self._refresh_board_tree_row(bn, table_num)
            self._init_penalty_tree()
            self._refresh_grade()

        self._pending_lead_ok_after = self.after(250, lambda: self._show_lead_ok_menu(tree, row_id, col, on_pick))
        return 'break'

    def _refresh_board_info(self, board_num):
        labels = self._board_info_labels.get(board_num)
        if not labels:
            return
        board_data = self.data['boards'].get(board_num, {})
        std_display = board_data.get('std_contract_full', '') or board_data.get('std_contract_raw', '') or '-'
        std_score = board_data.get('std_score', '')
        std_score_text = std_score if std_score != '' and std_score is not None else '-'
        for key in ('main', 'fallback'):
            lbl = labels.get(key)
            prefix = labels.get(key + '_prefix')
            if lbl and prefix:
                try:
                    lbl.config(text=prefix % (std_display, std_score_text))
                except Exception:
                    pass

    @staticmethod
    def _col_name(tree, col_id):
        col_index = int(col_id.replace('#', '')) - 1
        dc = tree['displaycolumns']
        if dc and dc != ('',) and dc != ('#all',) and '#all' not in dc:
            return dc[col_index]
        return tree['columns'][col_index]

    @staticmethod
    def _num_display(v):
        return '' if v is None else v

    @staticmethod
    def _correct_display(val):
        if val == 1 or val == '正确':
            return '正确'
        if val == 0 or val == '错误':
            return '错误'
        return val or ''

    def _refresh_board_tree_row(self, board_num, table_num):
        sel_info = self._board_trees.get(board_num)
        if not sel_info:
            return
        tree = sel_info['tree']
        if str(table_num) not in tree.get_children():
            return
        row_data = self.data['boards'].get(board_num, {}).get('table_rows', {}).get(table_num, {})
        table_info = None
        for t in self.data['tables']:
            if t['table_num'] == table_num:
                table_info = t
                break

        seat_names = {}
        for _p in ('N', 'E', 'S', 'W'):
            _raw = table_info.get({'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[_p], '') if table_info else ''
            if str(_raw).strip():
                seat_names[_p] = str(_raw).strip()

        is_three = len(seat_names) == 3
        rot_names = None
        if is_three and table_info:
            _sb = str(table_info.get('start_board', '') or '').strip()
            if _sb.isdigit():
                try:
                    _init = {'N': None, 'E': None, 'S': None, 'W': None}
                    _init.update(seat_names)
                    _rot = simulate_rotation(_init, int(_sb), self.boards_count)
                    for _r in _rot:
                        if _r['board'] == board_num:
                            rot_names = _r
                            break
                except Exception:
                    rot_names = None

        lead_raw = row_data.get('lead', '') or ''
        ci = row_data.get('contract_input', '') or ''
        decl = ci[0] if ci and ci[0] in 'NESW' else ''
        lok = row_data.get('lead_ok')
        lok_text = {'ok': '✓', 'err': '✗', 'bad_hand': '手外'}.get(lok or '', '')
        display_lead = lead_raw
        extra_tags = []
        if lok == 'err' and lead_raw:
            lead_pos = lead_seat(decl) if decl else ''
            if lead_pos:
                if rot_names:
                    lead_name = rot_names.get(lead_pos) or ''
                elif table_info:
                    lead_name = table_info.get(
                        {'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[lead_pos], '') or ''
                else:
                    lead_name = ''
                if lead_name:
                    display_lead = lead_raw + ' ' + lead_name
            extra_tags.append('lead_err')
        elif lok == 'bad_hand' and lead_raw:
            extra_tags.append('lead_bad')
        tag = 'odd' if (table_num - 1) % 2 == 1 else 'even'
        all_tags = (tag,) + tuple(extra_tags)
        if rot_names:
            north_name = rot_names.get('N') or ''
            south_name = rot_names.get('S') or ''
        else:
            north_name = table_info.get('north', '') if table_info else ''
            south_name = table_info.get('south', '') if table_info else ''
        players_str = 'N:%s S:%s' % (north_name or '?', south_name or '?')
        tree.item(str(table_num), values=(
            table_num,
            players_str,
            self._num_display(row_data.get('actual_score')),
            self._num_display(row_data.get('score_diff')),
            self._num_display(row_data.get('imp')),
            ci,
            self._correct_display(row_data.get('contract_correct', '')),
            display_lead,
            lok_text,
        ), tags=all_tags)

    def _refresh_table_tree_row(self, table_num, board_num):
        tree = self._table_trees.get(table_num)
        if not tree:
            return
        if str(board_num) not in tree.get_children():
            return
        row_data = self.data['boards'].get(board_num, {}).get('table_rows', {}).get(table_num, {})
        table_info = None
        for t in self.data['tables']:
            if t['table_num'] == table_num:
                table_info = t
                break

        seat_names = {}
        for _p in ('N', 'E', 'S', 'W'):
            _raw = table_info.get({'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[_p], '') if table_info else ''
            if str(_raw).strip():
                seat_names[_p] = str(_raw).strip()
        is_three = len(seat_names) == 3
        rot_names = None
        if is_three and table_info:
            _sb = str(table_info.get('start_board', '') or '').strip()
            if _sb.isdigit():
                try:
                    _init = {'N': None, 'E': None, 'S': None, 'W': None}
                    _init.update(seat_names)
                    _rot = simulate_rotation(_init, int(_sb), self.boards_count)
                    for _r in _rot:
                        if _r['board'] == board_num:
                            rot_names = _r
                            break
                except Exception:
                    rot_names = None

        lead_raw = row_data.get('lead', '') or ''
        ci = row_data.get('contract_input', '') or ''
        decl = ci[0] if ci and ci[0] in 'NESW' else ''
        lok = row_data.get('lead_ok')
        lok_text = {'ok': '✓', 'err': '✗', 'bad_hand': '手外'}.get(lok or '', '')
        display_lead = lead_raw
        extra_tags = []
        if lok == 'err' and lead_raw:
            lead_pos = lead_seat(decl) if decl else ''
            if lead_pos:
                if rot_names:
                    lead_name = rot_names.get(lead_pos) or ''
                elif table_info:
                    lead_name = table_info.get(
                        {'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[lead_pos], '') or ''
                else:
                    lead_name = ''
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
            self._num_display(row_data.get('actual_score')),
            self._num_display(row_data.get('score_diff')),
            self._num_display(row_data.get('imp')),
            ci,
            '',
            self._correct_display(row_data.get('contract_correct', '')),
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
        self._table_name_labels = {}
        self._board_tabs = {}
        self._board_trees = {}
        self._board_info_labels = {}

        for bn in range(1, self.boards_count + 1):
            self._build_board_first_tab(bn)
        for t in range(1, self.tables_count + 1):
            self._build_table_tab(t)

        self._build_grade_tab()

    def _build_standard_tab(self):
        frame = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(frame, text='标准结果')

        pbn_row = ttk.Frame(frame)
        pbn_row.pack(fill='x', pady=(0, 5))
        ttk.Button(pbn_row, text='加载牌型表', command=self._manual_load_pbn).pack(side='left', padx=(0, 10))
        self.pbn_status_label = ttk.Label(pbn_row, text=self._pbn_status_text(), foreground='gray')
        self.pbn_status_label.pack(side='left')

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
        self._recalc_board_scores(board_num)

    def _recalc_board_scores(self, board_num):
        board_data = self.data['boards'].get(board_num, {})
        std_score = board_data.get('std_score')
        table_rows = board_data.get('table_rows', {})
        for tn, row_data in table_rows.items():
            actual = row_data.get('actual_score')
            if actual is not None and std_score is not None:
                try:
                    row_data['score_diff'] = actual - std_score
                    row_data['imp'] = calc_imp(row_data['score_diff'])
                except Exception:
                    pass
            else:
                row_data['score_diff'] = None
                row_data['imp'] = None
            self._refresh_table_tree_row(tn, board_num)
            self._refresh_board_tree_row(board_num, tn)
        self._refresh_board_info(board_num)
        self._refresh_grade()

    def _update_standard_row(self, board_num):
        var = self.standard_input_vars.get(board_num)
        if not var:
            return
        text = var.get().strip()
        item = self._standard_items.get(board_num)
        if not item:
            return

        board_data = self.data['boards'].setdefault(board_num, {})

        if not text:
            board_data['std_contract_raw'] = ''
            board_data['std_contract_full'] = ''
            board_data['std_score'] = None
            inferred_full = self.data['boards'].get(board_num, {}).get('std_contract_full', '')
            inferred_score = self.data['boards'].get(board_num, {}).get('std_score', '')
            self.standard_tree.set(item, 'pure_contract', inferred_full)
            self.standard_tree.set(item, 'score', str(inferred_score) if inferred_score not in ('', None) else '')
            return

        contracts = []
        num_scores = []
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
                if score is not None:
                    num_scores.append(score)

        board_data['std_contract_raw'] = text
        board_data['std_contract_full'] = text
        if num_scores:
            avg = sum(num_scores) / len(num_scores)
            board_data['std_score'] = round(avg, 1)
        else:
            board_data['std_score'] = None

        display_scores = [str(s) for s in num_scores] if num_scores else []
        self.standard_tree.set(item, 'pure_contract', ', '.join(contracts))
        self.standard_tree.set(item, 'score', ', '.join(display_scores))

    def _on_standard_double_click(self, event):
        tree = self.standard_tree
        row_id = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not row_id or not col:
            return
        col_index = int(col.replace('#', '')) - 1
        col_name = tree['columns'][col_index]
        if col_name != 'input':
            return
        bn = int(row_id)
        bbox = tree.bbox(row_id, col)
        if not bbox:
            return
        x, y, w, h = bbox
        var = self.standard_input_vars.get(bn)
        cur_val = var.get() if var else tree.set(row_id, col)

        tlp = tk.Toplevel(self)
        tlp.overrideredirect(True)
        tlp.grab_set()
        self._table_edit_entry = tlp

        default_decl = declarer_by_board(bn)
        self._build_contract_picker(
            tlp, x + tree.winfo_rootx(), y + tree.winfo_rooty() + h + 2,
            cur_val,
            lambda v: (var.set(v), tree.set(row_id, col, v), self._update_standard_row(bn)) if var else (tree.set(row_id, col, v), self._update_standard_row(bn)),
            use_std_text=None, multi=True, force_declarer=default_decl
        )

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
            self._board_info_labels.setdefault(board_num, {})['main'] = info_bar
            self._board_info_labels.setdefault(board_num, {})['main_prefix'] = '%s   庄家 %s   明手 %s   首攻 %s    |    标准结果: %%s   标准分: %%s' % (
                dealer_text, actual_declarer, dummy, leader)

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
            fallback_lbl = ttk.Label(board_frame, text='（未找到第 %d 副牌的 pbn 数据）  标准结果: %s   标准分: %s' % (
                board_num, std_display, std_score_text
            ), foreground='#888', font=('', 14))
            fallback_lbl.pack()
            self._board_info_labels.setdefault(board_num, {})['fallback'] = fallback_lbl
            self._board_info_labels.setdefault(board_num, {})['fallback_prefix'] = '（未找到第 %d 副牌的 pbn 数据）  标准结果: %%s   标准分: %%s' % board_num

        result_frame = ttk.LabelFrame(frame, text='各桌成绩（横向视角） - 双击行编辑', padding=6)
        result_frame.pack(fill='both', expand=True)

        cols = ('table', 'players', 'score', 'diff', 'imp', 'contract', 'correct', 'lead', 'lead_ok')
        tree = ttk.Treeview(result_frame, columns=cols, show='headings', height=20)
        headings = [('table', '桌号', 55), ('players', '牌手', 110),
                    ('score', '实际分(NS)', 90), ('diff', '分差', 60), ('imp', 'IMP', 60),
                    ('contract', '定约和结果', 120),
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

            seat_names = {}
            for _p in ('N', 'E', 'S', 'W'):
                _raw = table_info.get({'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[_p], '') if table_info else ''
                if str(_raw).strip():
                    seat_names[_p] = str(_raw).strip()

            is_three = len(seat_names) == 3
            rot_names = None
            if is_three and table_info:
                _sb = str(table_info.get('start_board', '') or '').strip()
                if _sb.isdigit():
                    try:
                        _init = {'N': None, 'E': None, 'S': None, 'W': None}
                        _init.update(seat_names)
                        _rot = simulate_rotation(_init, int(_sb), self.boards_count)
                        for _r in _rot:
                            if _r['board'] == board_num:
                                rot_names = _r
                                break
                    except Exception:
                        rot_names = None

            if rot_names:
                north_name = rot_names.get('N') or ''
                south_name = rot_names.get('S') or ''
                east_name = rot_names.get('E') or ''
                west_name = rot_names.get('W') or ''

            players_str = 'N:%s S:%s' % (north_name or '?', south_name or '?')

            row_data = self.data['boards'].get(board_num, {}).get('table_rows', {}).get(tn, {})

            ci = row_data.get('contract_input', '') or ''
            decl = ci[0] if ci and ci[0] in 'NESW' else ''
            lok = row_data.get('lead_ok')
            lok_text = {'ok': '✓', 'err': '✗', 'bad_hand': '手外'}.get(lok or '', '')
            lead_raw = row_data.get('lead', '') or ''

            display_lead = lead_raw
            extra_tags = []
            if lok == 'err' and lead_raw:
                lead_pos = lead_seat(decl) if decl else ''
                if lead_pos:
                    if rot_names:
                        lead_name = rot_names.get(lead_pos) or ''
                    else:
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
                self._num_display(row_data.get('actual_score')),
                self._num_display(row_data.get('score_diff')),
                self._num_display(row_data.get('imp')),
                ci,
                self._correct_display(row_data.get('contract_correct', '')),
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
                'completed': 0, 'settle_boards': 0,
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
            self._table_name_labels.pop(tn, None)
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

        import tempfile as _tf
        tmp = _tf.NamedTemporaryFile(suffix='.xlsx', delete=False)
        out_path = tmp.name
        tmp.close()
        seating_wb.save(out_path)
        seating_wb.close()

        try:
            _os.startfile(out_path)
        except Exception:
            pass

    def _renumber_tables(self):
        row_list = []
        for item_iid in self.tables_tree.get_children():
            vals = list(self.tables_tree.item(item_iid, 'values'))
            row_list.append(vals)

        for item_iid in self.tables_tree.get_children():
            self.tables_tree.delete(item_iid)

        new_table_trees = {}
        new_name_labels = {}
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
            if old_tn in self._table_name_labels:
                new_name_labels[new_tn] = self._table_name_labels.pop(old_tn)

        self._table_trees.update(new_table_trees)
        self._table_name_labels.update(new_name_labels)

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
        pairs = self._load_pairs_from_tables()
        if not pairs:
            pairs = self._load_pairs_for_dialog()
        dlg = SeatingAutoDialog(self, pairs, self.tables_count, self._get_student_names(),
                                reload_callback=self._load_pairs_for_dialog)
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

    def _load_pairs_from_tables(self):
        tables = self.data['tables']
        pairs = []
        for table_idx, t in enumerate(tables):
            n = (t.get('north') or '').strip()
            s = (t.get('south') or '').strip()
            e = (t.get('east') or '').strip()
            w = (t.get('west') or '').strip()
            ns_pair = {'p1': n, 'p2': s, 'avg': 10.0} if n and s else None
            ew_pair = {'p1': e, 'p2': w, 'avg': 10.0} if e and w else None
            if table_idx % 2 == 0:
                if ns_pair:
                    pairs.append(ns_pair)
                if ew_pair:
                    pairs.append(ew_pair)
            else:
                if ew_pair:
                    pairs.append(ew_pair)
                if ns_pair:
                    pairs.append(ns_pair)
        return pairs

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
                'completed': 0, 'settle_boards': 0,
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
                if tab_info and tab_info['tree'].exists(str(tn)):
                    old_vals = list(tab_info['tree'].item(str(tn), 'values'))
                    old_vals[1] = n
                    old_vals[2] = s
                    tab_info['tree'].item(str(tn), values=tuple(old_vals))
            lbl = self._table_name_labels.get(tn)
            if lbl:
                lbl.config(text='N: %s  S: %s  |  E: %s  W: %s' % (n, s, e, w))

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
                    t['start_board'] = dlg.result.get('start_board', '').strip()
                    name_count = sum(1 for n in [t['north'], t['south'], t['east'], t['west']] if str(n or '').strip())
                    t['three_person'] = name_count == 3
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

            lbl = self._table_name_labels.get(table_num)
            if lbl:
                lbl.config(text='N: %s  S: %s  |  E: %s  W: %s' % (
                    raw_n, raw_s, raw_e, raw_w,
                ))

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
        name_label = ttk.Label(top, text=names, font=('', 11, 'bold'))
        name_label.pack(side='left')
        self._table_name_labels[table_num] = name_label

        tip = ttk.Label(frame, text='提示：请先在"标准结果"tab录入所有牌的标准结果。每副牌录入实际得分（南北视角），程序自动算分差和IMP。', foreground='gray')
        tip.pack(anchor='w', pady=5)

        cols = ('board', 'declarer', 'actual_score', 'score_diff', 'imp', 'contract_input', 'pure_contract', 'correct', 'lead', 'lead_ok')
        tree_frame = ttk.Frame(frame)
        tree_frame.pack(fill='both', expand=True)

        tree = ttk.Treeview(tree_frame, columns=cols, show='headings', height=25)
        for c, t, w, a in [
            ('board', '牌号', 50, 'center'),
            ('declarer', '默认庄', 60, 'center'),
            ('actual_score', '实际得分(NS)', 110, 'center'),
            ('score_diff', '分差', 60, 'center'),
            ('imp', 'IMP', 60, 'center'),
            ('contract_input', '定约和结果', 130, 'center'),
            ('pure_contract', '纯定约', 80, 'center'),
            ('correct', '定约正确', 75, 'center'),
            ('lead', '首引牌张', 90, 'center'),
            ('lead_ok', '首攻对?', 75, 'center'),
        ]:
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor=a)
        tree.tag_configure('odd', background='#f5f5f5')
        tree.tag_configure('even', background='#ffffff')
        tree.configure(displaycolumns=('board', 'declarer', 'actual_score', 'score_diff', 'imp', 'contract_input', 'correct', 'lead', 'lead_ok'))
        tree.pack(side='left', fill='both', expand=True)

        scroll = ttk.Scrollbar(tree_frame, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')

        self._table_trees[table_num] = tree

        for i in range(1, self.boards_count + 1):
            declarer = declarer_by_board(i)
            board_data = self.data['boards'].get(i, {})
            row_data = board_data.get('table_rows', {}).get(table_num, {})

            seat_names = {}
            for _p in ('N', 'E', 'S', 'W'):
                _raw = table_info.get({'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[_p], '') if table_info else ''
                if str(_raw).strip():
                    seat_names[_p] = str(_raw).strip()
            is_three = len(seat_names) == 3
            rot_names = None
            if is_three and table_info:
                _sb = str(table_info.get('start_board', '') or '').strip()
                if _sb.isdigit():
                    try:
                        _init = {'N': None, 'E': None, 'S': None, 'W': None}
                        _init.update(seat_names)
                        _rot = simulate_rotation(_init, int(_sb), self.boards_count)
                        for _r in _rot:
                            if _r['board'] == i:
                                rot_names = _r
                                break
                    except Exception:
                        rot_names = None

            actual_score = self._num_display(row_data.get('actual_score'))
            score_diff = self._num_display(row_data.get('score_diff'))
            imp_val = self._num_display(row_data.get('imp'))
            contract_raw = row_data.get('contract_input', '') or ''
            lead = row_data.get('lead', '') or ''
            correct = self._correct_display(row_data.get('contract_correct', ''))
            lead_ok = row_data.get('lead_ok')
            lead_ok_text = {'ok': '✓', 'err': '✗', 'bad_hand': '手外'}.get(lead_ok or '', '')

            display_lead = lead
            extra_tags = []
            if lead_ok == 'err' and lead:
                ci_disp = contract_raw
                if ci_disp and ci_disp[0] in 'NESW':
                    lead_pos = lead_seat(ci_disp[0])
                    if rot_names:
                        lead_name = rot_names.get(lead_pos) or ''
                    else:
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
                        values=(i, declarer, actual_score, score_diff, imp_val, contract_raw, '', correct, display_lead, lead_ok_text),
                        tags=all_tags)

        tree.bind('<Double-1>', lambda e, tn=table_num: self._on_table_cell_edit(e, tn))
        tree.bind('<ButtonRelease-1>', lambda e, tn=table_num: self._on_table_click_lead_ok(e, tn))
        tree.bind('<Motion>', lambda e, tn=table_num: self._on_table_motion(e, tn))
        tree.bind('<Leave>', lambda e: self._hide_row_tooltip())

        save_row = ttk.Frame(frame)
        save_row.pack(fill='x', pady=5)
        ttk.Label(save_row, text='双击单元格直接编辑：定约和结果、首引牌张；单击最后一列下拉选择首攻对?（实际得分根据定约自动计算）', foreground='gray').pack(side='left')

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

        top_frame = ttk.LabelFrame(frame, text='桌数据汇总（双击结算副数可手动编辑，默认跟随完成牌数）', padding=6)
        top_frame.pack(fill='both', expand=True)

        cols = ('table', 'N', 'S', 'E', 'W', 'NS_IMP', 'EW_IMP', 'NS_adj', 'EW_adj',
                'NS_VP', 'EW_VP', 'done', 'settle')
        t = ttk.Treeview(top_frame, columns=cols, show='headings', height=5)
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
        vsb1 = ttk.Scrollbar(top_frame, orient='vertical', command=t.yview)
        t.configure(yscrollcommand=vsb1.set)
        t.pack(side='left', fill='both', expand=True)
        vsb1.pack(side='right', fill='y')
        t.bind('<Double-1>', self._on_grade_tree_double)
        self._grade_tree = t
        self._grade_edit_entry = None

        penalty_frame = ttk.LabelFrame(frame, text='手动处罚（每行一条，格式：桌号  内容  NS调整分  EW调整分）', padding=5)
        penalty_frame.pack(fill='both', expand=True, pady=5)
        pcols = ('table', 'desc', 'ns', 'ew')
        pbtn_frame = ttk.Frame(penalty_frame)
        pbtn_frame.pack(fill='y', side='left', padx=(0, 8))
        ttk.Button(pbtn_frame, text='添加行', command=self._add_penalty_row).pack(fill='x')
        ttk.Button(pbtn_frame, text='删除选中', command=self._del_penalty_row).pack(fill='x', pady=(5, 0))
        pt_wrap = ttk.Frame(penalty_frame)
        pt_wrap.pack(side='left', fill='both', expand=True)
        pt = ttk.Treeview(pt_wrap, columns=pcols, show='headings', height=4)
        for c, h, w in [
            ('table', '桌号', 55), ('desc', '处罚内容', 280),
            ('ns', 'NS调整分', 75), ('ew', 'EW调整分', 75),
        ]:
            pt.heading(c, text=h)
            pt.column(c, width=w, anchor='center')
        pt.bind('<Double-1>', lambda e: self._edit_penalty_cell(e))
        self._penalty_tree = pt
        vsb_p = ttk.Scrollbar(pt_wrap, orient='vertical', command=pt.yview)
        pt.configure(yscrollcommand=vsb_p.set)
        pt.pack(side='left', fill='both', expand=True)
        vsb_p.pack(side='right', fill='y')

        bot_frame = ttk.LabelFrame(frame, text='个人统计', padding=6)
        bot_frame.pack(fill='both', expand=True, pady=(5, 0))

        pcols2 = ('pos', 'name', 'declarer', 'contract_ok', 'correct_rate', 'lead_err')
        pt2 = ttk.Treeview(bot_frame, columns=pcols2, show='headings', height=8)
        for c, h, w in [
            ('pos', '方位', 50), ('name', '姓名', 100),
            ('declarer', '做庄数', 65), ('contract_ok', '定约正确数', 80),
            ('correct_rate', '正确率', 70), ('lead_err', '首引错误数', 80),
        ]:
            pt2.heading(c, text=h)
            pt2.column(c, width=w, anchor='center')
        pt2.tag_configure('odd', background='#f5f5f5')
        vsb2 = ttk.Scrollbar(bot_frame, orient='vertical', command=pt2.yview)
        pt2.configure(yscrollcommand=vsb2.set)
        pt2.pack(side='left', fill='both', expand=True)
        vsb2.pack(side='right', fill='y')
        self._grade_pstats_tree = pt2
        self._grade_pstats_tree.bind('<Double-1>', self._on_pstats_double)

        self._grade_lead_errors = {tn: {'N': 0, 'S': 0, 'E': 0, 'W': 0}
                                    for tn in range(1, self.tables_count + 1)}

        self._refresh_grade()
        self._auto_detect_bad_hand()
        self._init_penalty_tree()
        self._refresh_grade()

    def _compute_adjustments(self):
        from .pbn_reader import lead_seat
        track_lead = self.cfg.get('track_opening_lead', False) if self.cfg else False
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
                if track_lead and lok == 'err':
                    ci = row.get('contract_input', '')
                    decl = ci[0] if ci and ci[0] in 'NESW' else ''
                    if decl:
                        from .pbn_reader import lead_seat
                        lead_pos = lead_seat(decl)
                        lead_errors_per_table[tn][lead_pos] += 1
                if self._is_three_table(tn):
                    continue
                if lok == 'bad_hand':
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
                if tn not in result or self._is_three_table(tn):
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
        track_lead = self.cfg.get('track_opening_lead', False) if self.cfg else False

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

            if track_lead:
                le = self._grade_lead_errors.get(tn, {'N': 0, 'S': 0, 'E': 0, 'W': 0})
                ns_lead = (le.get('N', 0) + le.get('S', 0)) * lead_penalty
                ew_lead = (le.get('E', 0) + le.get('W', 0)) * lead_penalty
            else:
                ns_lead = ew_lead = 0

            bh = self._grade_bad_hand_adj.get(tn, [0, 0])
            cb = self._grade_contract_bonus_adj.get(tn, [0, 0])
            mp = self._grade_manual_penalty_adj.get(tn, [0, 0])
            total_ns_adj = ns_adj + bh[0] + cb[0] + mp[0]
            total_ew_adj = ew_adj + bh[1] + cb[1] + mp[1]
            ns_final = ns_imp_sum + total_ns_adj - ns_lead
            ew_final = ew_imp_sum + total_ew_adj - ew_lead

            settle = table_info.get('settle_boards')
            if table_info.get('_settle_manual'):
                settle = settle if settle is not None else completed
            else:
                settle = completed
            settle = max(0, min(settle, self.boards_count))
            table_info['settle_boards'] = settle

            is_three = sum(1 for k in ('north', 'south', 'east', 'west') if str(table_info.get(k, '') or '').strip()) == 3
            tag = 'odd' if (tn - 1) % 2 == 1 else 'even'
            if settle <= 0 or is_three:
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
        self._init_penalty_tree()

    def _refresh_grade_pstats(self, board_sums):
        from .rotation import simulate_rotation

        for item in self._grade_pstats_tree.get_children():
            self._grade_pstats_tree.delete(item)

        for tn in range(1, self.tables_count + 1):
            table_info = self.data['tables'][tn - 1] if tn - 1 < len(self.data['tables']) else {}
            seat_names = {}
            for pos in ['N', 'S', 'E', 'W']:
                nm = table_info.get({'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[pos], '') or ''
                if str(nm).strip():
                    seat_names[pos] = str(nm).strip()

            is_three = len(seat_names) == 3
            start_board_str = str(table_info.get('start_board', '') or '').strip()
            has_rotation = is_three and start_board_str.isdigit()

            person_stats = {}

            if not is_three:
                for pos, name in seat_names.items():
                    person_stats[name] = {'pos': pos, 'declarer': 0, 'contract_ok': 0, 'lead_err': 0}
                for bn in range(1, self.boards_count + 1):
                    row = self.data['boards'].get(bn, {}).get('table_rows', {}).get(tn, {})
                    if row.get('skip'):
                        continue
                    ci = row.get('contract_input', '')
                    lok = row.get('lead_ok')
                    decl_seat = ci[0] if ci and ci[0] in 'NESW' else ''
                    if decl_seat and decl_seat in seat_names:
                        nm = seat_names[decl_seat]
                        person_stats[nm]['declarer'] += 1
                        if row.get('contract_correct') in ('正确', 1):
                            person_stats[nm]['contract_ok'] += 1
                    if lok == 'err':
                        from .pbn_reader import lead_seat
                        lead_pos = lead_seat(decl_seat) if decl_seat else ''
                        if lead_pos and lead_pos in seat_names:
                            nm = seat_names[lead_pos]
                            person_stats[nm]['lead_err'] += 1

            elif has_rotation:
                init_seats = {'N': None, 'E': None, 'S': None, 'W': None}
                init_seats.update(seat_names)
                try:
                    rot = simulate_rotation(init_seats, int(start_board_str), self.boards_count)
                except Exception:
                    rot = []
                all_names = set(seat_names.values())
                for nm in all_names:
                    person_stats[nm] = {'pos': '', 'declarer': 0, 'contract_ok': 0, 'lead_err': 0}
                for entry in rot:
                    bn = entry['board']
                    if bn < 1 or bn > self.boards_count:
                        continue
                    row = self.data['boards'].get(bn, {}).get('table_rows', {}).get(tn, {})
                    if row.get('skip'):
                        continue
                    ci = row.get('contract_input', '')
                    lok = row.get('lead_ok')
                    decl_seat = ci[0] if ci and ci[0] in 'NESW' else ''
                    decl_name = entry.get(decl_seat) if decl_seat else None
                    if decl_name and decl_name in person_stats:
                        person_stats[decl_name]['declarer'] += 1
                        if row.get('contract_correct') in ('正确', 1):
                            person_stats[decl_name]['contract_ok'] += 1
                    if lok == 'err':
                        from .pbn_reader import lead_seat
                        lead_pos = lead_seat(decl_seat) if decl_seat else ''
                        lead_name = entry.get(lead_pos) if lead_pos else None
                        if lead_name and lead_name in person_stats:
                            person_stats[lead_name]['lead_err'] += 1

            else:
                for pos, name in seat_names.items():
                    person_stats[name] = {'pos': pos, 'declarer': '', 'contract_ok': '', 'lead_err': ''}
                manual = table_info.get('_manual_pstats', {})
                for nm, vals in manual.items():
                    if nm in person_stats:
                        person_stats[nm]['declarer'] = vals.get('declarer', '')
                        person_stats[nm]['contract_ok'] = vals.get('contract_ok', '')
                        person_stats[nm]['lead_err'] = vals.get('lead_err', '')

            for pos in ['N', 'S', 'E', 'W']:
                name = seat_names.get(pos, '')
                if not name:
                    continue
                st = person_stats.get(name, {'pos': pos, 'declarer': '', 'contract_ok': '', 'lead_err': ''})
                d = st['declarer']
                ok = st['contract_ok']
                if isinstance(d, int) and isinstance(ok, int) and d > 0:
                    rate = '%.0f%%' % (ok * 100 / d)
                elif isinstance(d, int) and d == 0:
                    rate = '-'
                else:
                    rate = ''
                le = st['lead_err']
                tag = 'odd' if (tn * 4 + ['N', 'S', 'E', 'W'].index(pos)) % 2 == 1 else 'even'
                self._grade_pstats_tree.insert('', 'end', iid='%d-%s' % (tn, pos), values=(
                    pos, name, d, ok, rate, le,
                ), tags=(tag,))

    def _on_grade_tree_double(self, event):
        region = self._grade_tree.identify('region', event.x, event.y)
        if region != 'cell':
            return
        col_id = self._grade_tree.identify_column(event.x)
        col_index = int(col_id.replace('#', '')) - 1
        col_name = self._grade_tree['columns'][col_index]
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
            table_info['_settle_manual'] = True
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

    def _on_pstats_double(self, event):
        tree = self._grade_pstats_tree
        region = tree.identify('region', event.x, event.y)
        if region != 'cell':
            return
        row_id = tree.identify_row(event.y)
        col_id = tree.identify_column(event.x)
        if not row_id or not col_id:
            return
        col_index = int(col_id.replace('#', '')) - 1
        col_name = tree['columns'][col_index]
        if col_name in ('pos', 'name', 'correct_rate'):
            return
        bbox = tree.bbox(row_id, col_id)
        if not bbox:
            return
        x, y, w, h = bbox
        cur_val = str(tree.set(row_id, col_name))
        entry = ttk.Entry(tree)
        entry.insert(0, cur_val if cur_val != '-' and cur_val else '')
        entry.select_range(0, 'end')
        entry.focus_set()
        entry.place(x=x, y=y, width=w, height=h)

        parts = row_id.split('-')
        tn = int(parts[0])
        pos = parts[1]
        table_info = self.data['tables'][tn - 1] if tn - 1 < len(self.data['tables']) else {}
        name = tree.set(row_id, 'name')

        def on_confirm(_e=None):
            raw = entry.get().strip()
            entry.destroy()
            if not raw:
                v = ''
            else:
                try:
                    v = int(raw)
                    if v < 0:
                        messagebox.showwarning('提示', '请输入非负整数')
                        return
                except ValueError:
                    messagebox.showwarning('提示', '请输入整数')
                    return
            table_info.setdefault('_manual_pstats', {})
            table_info['_manual_pstats'].setdefault(name, {})
            table_info['_manual_pstats'][name][col_name] = v
            self._refresh_grade()

        def on_cancel(_e=None):
            entry.destroy()

        entry.bind('<Return>', on_confirm)
        entry.bind('<FocusOut>', on_confirm)
        entry.bind('<Escape>', on_cancel)

    def _init_penalty_tree(self):
        self._compute_adjustments()

        for item in self._penalty_tree.get_children():
            self._penalty_tree.delete(item)

        covered_tables = set()
        for line in self.data.get('penalties', []):
            if '首引牌张不在首攻人手中' in line:
                m = re.search(r'第(\d+)桌', line)
                boards_m = re.search(r'第(\S+?)副', line)
                ns_m = re.search(r'NS(-?\d+)', line)
                ew_m = re.search(r'EW(-?\d+)', line)
                tn = int(m.group(1)) if m else None
                ns_v = int(ns_m.group(1)) if ns_m else 0
                ew_v = int(ew_m.group(1)) if ew_m else 0
                boards_str = boards_m.group(1) if boards_m else ''
                if tn:
                    desc = '首引牌张不在首攻人手中（第%s副）' % boards_str if boards_str else '首引牌张不在首攻人手中'
                    self._penalty_tree.insert('', 'end', values=(
                        str(tn), desc, str(ns_v), str(ew_v)))
                    covered_tables.add(tn)
            else:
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
        bad_hand_rows = []
        for s in sel:
            vals = self._penalty_tree.item(s, 'values')
            if vals and '首引牌张不在首攻人手中' in str(vals[1]):
                bad_hand_rows.append(vals)
            self._penalty_tree.delete(s)
        for vals in bad_hand_rows:
            try:
                tn = int(str(vals[0]).strip())
            except (ValueError, IndexError):
                continue
            boards_m = re.search(r'第\s*(\S+?)\s*副', str(vals[1]))
            target_boards = set()
            if boards_m:
                for b in boards_m.group(1).split('/'):
                    try:
                        target_boards.add(int(b))
                    except ValueError:
                        pass
            for bn in range(1, self.boards_count + 1):
                if target_boards and bn not in target_boards:
                    continue
                row = self.data['boards'].get(bn, {}).get('table_rows', {}).get(tn)
                if row and row.get('lead_ok') == 'bad_hand':
                    row['lead_ok'] = None
        self._apply_penalties()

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
            self._apply_penalties()

        def on_cancel(_e=None):
            entry.destroy()

        entry.bind('<Return>', on_confirm)
        entry.bind('<FocusOut>', on_confirm)
        entry.bind('<Escape>', on_cancel)

    def _apply_penalties(self):
        manual = []
        for item in self._penalty_tree.get_children():
            vals = self._penalty_tree.item(item, 'values')
            if not vals or all(str(v).strip() == '' for v in vals):
                continue
            tn, desc, ns, ew = [str(v).strip() for v in vals]
            if not tn or '首引牌张不在首攻人手中' in desc:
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
                manual.append(line)

        merged = self._rebuild_bad_hand_penalties()
        self.data['penalties'] = merged + manual

        self._grade_manual_penalty_adj = self._parse_manual_penalties()
        self._init_penalty_tree()
        self._refresh_grade()

    def _apply_table_edit(self, raw, table_num, board_num, col_name):
        row_data = self.data['boards'].setdefault(board_num, {}).setdefault('table_rows', {}).setdefault(table_num, {})
        row_data['skip'] = False
        if col_name in ('actual_score', 'contract_input', 'lead'):
            table_info = self.data['tables'][table_num - 1] if table_num - 1 < len(self.data['tables']) else {}
            table_info.pop('_settle_manual', None)
        if col_name == 'contract_input':
            row_data['contract_input'] = raw
        elif col_name == 'lead':
            row_data['lead'] = raw
        ci = str(row_data.get('contract_input', '') or '')
        if ci:
            parsed = parse_result_string(ci)
            if parsed:
                pure = parsed['pure_contract']
                std_var = self.standard_input_vars.get(board_num)
                std_text = std_var.get().strip().upper() if std_var else ''
                correct = 0
                if std_text:
                    std_contracts = []
                    for part in re.split(r'[,/;]', std_text):
                        part = part.strip().upper()
                        if part:
                            p = parse_result_string(part)
                            if p:
                                std_contracts.append(p['pure_contract'])
                    correct = 1 if pure in std_contracts else 0
                row_data['contract_correct'] = correct
                if parsed.get('has_result'):
                    sign = parsed['sign']
                    tricks = parsed['tricks']
                    if sign == '+':
                        trick_diff = tricks
                    elif sign == '=':
                        trick_diff = 0
                    else:
                        trick_diff = -tricks
                    std_score = self.data['boards'].get(board_num, {}).get('std_score')
                    if parsed.get('declarer') and parsed.get('level') and parsed.get('suit'):
                        s = calc_score(parsed['level'], parsed['suit'], trick_diff)
                        if parsed['declarer'] in ('E', 'W'):
                            s = -s
                        row_data['actual_score'] = s
                        if std_score is not None:
                            row_data['score_diff'] = s - std_score
                            row_data['imp'] = calc_imp(row_data['score_diff'])
                        else:
                            row_data['score_diff'] = None
                            row_data['imp'] = None
                else:
                    row_data['actual_score'] = None
                    row_data['score_diff'] = None
                    row_data['imp'] = None
        elif ci == '':
            row_data['actual_score'] = None
            row_data['score_diff'] = None
            row_data['imp'] = None
            row_data['contract_correct'] = None
        self._refresh_table_row(table_num, board_num)
        self._refresh_board_tree_row(board_num, table_num)
        self._refresh_grade()

    def _apply_table_combined_edit(self, table_num, board_num, contract_val, lead_val):
        row_data = self.data['boards'].setdefault(board_num, {}).setdefault('table_rows', {}).setdefault(table_num, {})
        row_data['skip'] = False
        row_data['contract_input'] = contract_val or ''
        row_data['lead'] = lead_val or ''

        ci = contract_val or ''
        if ci:
            parsed = parse_result_string(ci)
            if parsed:
                pure = parsed['pure_contract']
                std_var = self.standard_input_vars.get(board_num)
                std_text = std_var.get().strip().upper() if std_var else ''
                correct = 0
                if std_text:
                    std_contracts = []
                    for part in re.split(r'[,/;]', std_text):
                        part = part.strip().upper()
                        if part:
                            p = parse_result_string(part)
                            if p:
                                std_contracts.append(p['pure_contract'])
                    correct = 1 if pure in std_contracts else 0
                row_data['contract_correct'] = correct
                if parsed.get('has_result'):
                    sign = parsed['sign']
                    tricks = parsed['tricks']
                    if sign == '+':
                        trick_diff = tricks
                    elif sign == '=':
                        trick_diff = 0
                    else:
                        trick_diff = -tricks
                    std_score = self.data['boards'].get(board_num, {}).get('std_score')
                    if parsed.get('declarer') and parsed.get('level') and parsed.get('suit'):
                        s = calc_score(parsed['level'], parsed['suit'], trick_diff)
                        if parsed['declarer'] in ('E', 'W'):
                            s = -s
                        row_data['actual_score'] = s
                        if std_score is not None:
                            row_data['score_diff'] = s - std_score
                            row_data['imp'] = calc_imp(row_data['score_diff'])
                        else:
                            row_data['score_diff'] = None
                            row_data['imp'] = None
                else:
                    row_data['actual_score'] = None
                    row_data['score_diff'] = None
                    row_data['imp'] = None
        else:
            row_data['actual_score'] = None
            row_data['score_diff'] = None
            row_data['imp'] = None
            row_data['contract_correct'] = None

        self._refresh_table_row(table_num, board_num)
        self._auto_check_lead_ok_single(board_num, table_num)
        self._refresh_table_row(table_num, board_num)
        self._refresh_board_tree_row(board_num, table_num)
        self._refresh_grade()

    def _on_table_cell_edit(self, event, table_num):
        self._cancel_pending_lead_ok()
        tree = self._table_trees.get(table_num)
        if not tree:
            return
        region = tree.identify('region', event.x, event.y)
        if region != 'cell':
            return
        row_id = tree.identify_row(event.y)
        col_id = tree.identify_column(event.x)
        if not row_id or not col_id:
            return
        col_name = self._col_name(tree, col_id)
        if col_name not in ('contract_input', 'lead'):
            return

        board_num = int(row_id)

        board_data = self.data['boards'].get(board_num, {})
        row_data = board_data.get('table_rows', {}).get(table_num, {})
        cur_contract = row_data.get('contract_input', '') or ''
        cur_lead = row_data.get('lead', '') or ''

        bbox = tree.bbox(row_id, col_id)
        if not bbox:
            return
        x, y, w, h = bbox

        tlp = tk.Toplevel(self)
        tlp.grab_set()
        self._table_edit_entry = tlp

        self._build_combined_row_editor(
            tlp, x + tree.winfo_rootx(), y + tree.winfo_rooty() + h + 2,
            board_num, table_num, cur_contract, cur_lead,
            lambda cv, lv: self._apply_table_combined_edit(table_num, board_num, cv, lv))

    def _build_contract_picker(self, tlp, px, py, cur_val, on_confirm, use_std_text=None, multi=True, force_declarer=None, default_declarer=None):
        frame = ttk.Frame(tlp, padding=6)
        frame.pack()

        def _split_multi(s):
            return [p.strip().upper() for p in re.split(r'[,/;]', s) if p.strip()]

        def _valid_parts(s):
            return [p for p in _split_multi(s) if parse_result_string(p)]

        if multi:
            selected = _valid_parts(cur_val) if cur_val else []
        else:
            first = _valid_parts(cur_val) if cur_val else []
            selected = [first[0]] if first else []
        selected_var = tk.StringVar(value=', '.join(selected))

        def close(val=None):
            if getattr(self, '_table_edit_entry', None) is tlp:
                self._table_edit_entry = None
            if val is not None:
                for part in _split_multi(val):
                    if not parse_result_string(part):
                        tk.messagebox.showwarning('无效定约', f'无法解析定约:\n{part}\n\n定约必须带庄位前缀 (N/E/S/W)，如 N4H=')
                        return
            tlp.grab_release()
            tlp.destroy()
            if val is not None:
                on_confirm(val)

        try:
            tlp.geometry(f'+{px}+{py}')
        except Exception:
            pass

        preview_var = tk.StringVar(value='')

        prev = None
        if cur_val:
            first = _split_multi(cur_val)[0]
            prev = parse_result_string(first)

        decl_init = prev['declarer'] if prev and prev.get('declarer') else ''
        if force_declarer:
            decl_init = force_declarer
        elif not decl_init and default_declarer:
            decl_init = default_declarer
        decl_var = tk.StringVar(value=decl_init)
        level_var = tk.StringVar(value=str(prev['level']) if prev and prev.get('level') else '')
        suit_var = tk.StringVar(value=prev['suit'] if prev and prev.get('suit') else '')
        trick_val = None
        if prev:
            sign = prev['sign']
            tricks = prev['tricks']
            if sign == '+':
                trick_val = tricks
            elif sign == '=':
                trick_val = 0
            else:
                trick_val = -tricks
        trick_str = tk.StringVar(value=str(trick_val) if trick_val is not None else '')

        def _update_preview():
            parts = [decl_var.get(), level_var.get(), suit_var.get()]
            p = ''.join(x for x in parts if x)
            tv = trick_str.get()
            if tv:
                try:
                    n = int(tv)
                    if n == 0:
                        p += '='
                    elif n > 0:
                        p += '+' + str(n)
                    else:
                        p += str(n)
                except ValueError:
                    pass
            preview_var.set(p)

        def _refresh_selected_display():
            selected_var.set(', '.join(selected))

        def _add_current():
            p = preview_var.get().strip()
            if not p:
                return
            if not parse_result_string(p):
                return
            if p in selected:
                return
            selected.append(p)
            _refresh_selected_display()

        def _replace_current():
            p = preview_var.get().strip()
            if not p:
                selected.clear()
                _refresh_selected_display()
                return
            if not parse_result_string(p):
                return
            selected.clear()
            selected.append(p)
            _refresh_selected_display()

        def _remove_idx(idx):
            if 0 <= idx < len(selected):
                del selected[idx]
                _refresh_selected_display()

        def _reset_picker():
            selected.clear()
            _refresh_selected_display()
            decl_var.set(''); level_var.set(''); suit_var.set(''); trick_str.set('')
            _rebuild_trick_btns()
            _update_preview()

        ttk.Label(frame, text='已选:' if multi else '已选(单):', font=('TkDefaultFont', 9)).grid(
            row=0, column=0, sticky='w', columnspan=2)
        ttk.Label(frame, textvariable=selected_var, foreground='#3060a0',
                  font=('TkDefaultFont', 9, 'bold')).grid(row=0, column=2, columnspan=13, sticky='w')

        if multi and selected:
            sel_frame = ttk.Frame(frame)
            sel_frame.grid(row=1, column=0, columnspan=15, sticky='w', pady=(2, 0))
            for i, s in enumerate(selected):
                ttk.Button(sel_frame, text=f'× {s}', width=10,
                           command=lambda idx=i: _remove_idx(idx)).pack(side='left', padx=1)

        preview_row = 2 if (multi and selected) else 1
        ttk.Label(frame, text='当前:', font=('TkDefaultFont', 9)).grid(
            row=preview_row, column=0, sticky='w', pady=(6 if selected else 0, 0))
        ttk.Label(frame, textvariable=preview_var, font=('TkDefaultFont', 11, 'bold')
                  ).grid(row=preview_row, column=1, columnspan=14, sticky='w', pady=(6 if selected else 0, 0))

        ttk.Label(frame, text='庄家' + ('(自动)' if force_declarer else '')).grid(row=preview_row + 1, column=0, sticky='w')
        for i, d in enumerate(['N', 'E', 'S', 'W']):
            state = 'disabled' if (force_declarer and d != force_declarer) else 'normal'
            ttk.Radiobutton(frame, text=d, value=d, variable=decl_var, state=state,
                            command=_update_preview).grid(row=preview_row + 1, column=1 + i)

        ttk.Label(frame, text='阶数').grid(row=preview_row + 2, column=0, sticky='w')
        for i in range(7):
            ttk.Button(frame, text=str(i + 1), width=3,
                       command=lambda v=str(i + 1): (level_var.set(v), _rebuild_trick_btns(), _update_preview())
                       ).grid(row=preview_row + 2, column=1 + i)

        ttk.Label(frame, text='花色').grid(row=preview_row + 3, column=0, sticky='w')
        suits = [('♠', 'S'), ('♥', 'H'), ('♦', 'D'), ('♣', 'C'), ('NT', 'NT')]
        for i, (sym, code) in enumerate(suits):
            ttk.Button(frame, text=sym, width=3,
                       command=lambda c=code: (suit_var.set(c), _update_preview())
                       ).grid(row=preview_row + 3, column=1 + i)

        _trick_btns_frame = None

        def _rebuild_trick_btns():
            nonlocal _trick_btns_frame
            if _trick_btns_frame is not None:
                _trick_btns_frame.destroy()
            _trick_btns_frame = ttk.Frame(frame)
            _trick_btns_frame.grid(row=preview_row + 4, column=0, columnspan=15, sticky='w')
            ttk.Label(_trick_btns_frame, text='赢输').grid(row=0, column=0, sticky='w')
            try:
                lv = int(level_var.get())
            except ValueError:
                lv = 1
            max_down = lv + 6
            max_make = 7 - lv
            trick_vals = []
            for n in range(-max_down, 0):
                trick_vals.append((str(n), str(n)))
            trick_vals.append(('=', '0'))
            for n in range(1, max_make + 1):
                trick_vals.append(('+' + str(n), str(n)))
            for i, (label, raw) in enumerate(trick_vals):
                ttk.Button(_trick_btns_frame, text=label, width=3,
                           command=lambda val=raw: (trick_str.set(val), _update_preview())
                           ).grid(row=i // 14, column=1 + i % 14, padx=1, pady=1)
            cur = trick_str.get()
            if cur:
                try:
                    cv = int(cur)
                    if cv < -max_down or cv > max_make:
                        trick_str.set('')
                except ValueError:
                    pass

        _rebuild_trick_btns()
        _update_preview()

        action_row = preview_row + 6
        if use_std_text is not None:
            ttk.Button(frame, text='用标准结果',
                       command=lambda: _load_first(use_std_text)).grid(row=action_row, column=1, columnspan=3, sticky='w')
            action_col = 5
        else:
            action_col = 1

        def _load_first(text):
            parts = _split_multi(text)
            if parts:
                fp = parts[0]
                p = parse_result_string(fp)
                if p:
                    decl_var.set(p['declarer'])
                    level_var.set(str(p['level']))
                    suit_var.set(p['suit'])
                    sign = p['sign']; tricks = p['tricks']
                    if sign == '+':
                        trick_str.set(str(tricks))
                    elif sign == '=':
                        trick_str.set('0')
                    else:
                        trick_str.set(str(-tricks))
                    _rebuild_trick_btns()
                    _update_preview()

        if multi:
            ttk.Button(frame, text='追加', width=6,
                       command=_add_current).grid(row=action_row, column=action_col, sticky='w', padx=1)
            ttk.Button(frame, text='替换', width=6,
                       command=_replace_current).grid(row=action_row, column=action_col + 1, sticky='w', padx=1)
            ttk.Button(frame, text='重置当前',
                       command=_reset_picker).grid(row=action_row, column=action_col + 2, sticky='w', padx=1)
            ttk.Button(frame, text='全部清除',
                       command=lambda: (selected.clear(), _refresh_selected_display())).grid(row=action_row, column=action_col + 3, sticky='w', padx=1)
        else:
            ttk.Button(frame, text='重置当前',
                       command=_reset_picker).grid(row=action_row, column=action_col, sticky='w', padx=1)

        btn_bar = ttk.Frame(frame)
        btn_bar.grid(row=action_row + 1, column=0, columnspan=15, pady=(6, 0))

        def _commit_close():
            p = preview_var.get().strip()
            if multi:
                if p and parse_result_string(p) and p not in selected:
                    selected.append(p)
                if selected:
                    close(', '.join(selected))
                elif p and parse_result_string(p):
                    close(p)
                else:
                    close('')
            else:
                if p and parse_result_string(p):
                    close(p)
                elif selected:
                    close(selected[0])
                else:
                    close('')

        ttk.Button(btn_bar, text='确定', width=8,
                   command=_commit_close).pack(side='left', padx=4)
        ttk.Button(btn_bar, text='取消', width=8,
                   command=lambda: close(None)).pack(side='left', padx=4)

        tlp.bind('<Escape>', lambda e: close(None))
        tlp.bind('<Return>', lambda e: _commit_close())

    def _build_lead_picker(self, tlp, px, py, cur_val, table_num, board_num, col_name):
        frame = ttk.Frame(tlp, padding=6)
        frame.pack()

        def close(val=None):
            if getattr(self, '_table_edit_entry', None) is tlp:
                self._table_edit_entry = None
            tlp.grab_release()
            tlp.destroy()
            if val is not None:
                self._apply_table_edit(val, table_num, board_num, col_name)

        try:
            tlp.geometry(f'+{px}+{py}')
        except Exception:
            pass

        ranks = ['A', 'K', 'Q', 'J', '10', '9', '8', '7', '6', '5', '4', '3', '2']
        suits = [('♠', 'S', '#1a1a1a'), ('♥', 'H', '#c02020'),
                 ('♦', 'D', '#c07020'), ('♣', 'C', '#1a6030')]

        ttk.Label(frame, text='选择首引牌张').grid(row=0, column=0, columnspan=14, pady=(0, 4))

        for r_idx, (sym, code, color) in enumerate(suits):
            ttk.Label(frame, text=sym, font=('TkDefaultFont', 12, 'bold'), foreground=color,
                      width=2, anchor='center').grid(row=1 + r_idx, column=0)
            for c_idx, rank in enumerate(ranks):
                card_val = code + rank
                tk.Button(frame, text=rank, width=4, height=1,
                          bg='#e8e8e8', activebackground='#d0d0d0',
                          fg=color,
                          command=lambda v=card_val: close(v)
                          ).grid(row=1 + r_idx, column=1 + c_idx, padx=1, pady=1)

        btn_bar = ttk.Frame(frame)
        btn_bar.grid(row=5, column=0, columnspan=14, pady=(6, 0))
        ttk.Button(btn_bar, text='清除', command=lambda: close('')).pack(side='left', padx=4)
        ttk.Button(btn_bar, text='取消', command=lambda: close(None)).pack(side='left', padx=4)

        tlp.bind('<Escape>', lambda e: close(None))

    def _build_combined_row_editor(self, tlp, px, py, board_num, table_num, cur_contract, cur_lead, row_apply_fn):
        frame = ttk.Frame(tlp, padding=8)
        frame.pack()

        std_var = self.standard_input_vars.get(board_num)
        use_std = std_var.get().strip().upper() if std_var else None
        default_decl = declarer_by_board(board_num)

        preview_var = tk.StringVar(value='')
        lead_var = tk.StringVar(value=cur_lead or '')

        prev = parse_result_string(cur_contract) if cur_contract else None
        decl_init = prev['declarer'] if prev else default_decl
        level_init = str(prev['level']) if prev and prev.get('level') else ''
        suit_init = prev['suit'] if prev else ''
        trick_val = None
        if prev and prev.get('has_result'):
            sign = prev['sign']; tricks = prev['tricks']
            if sign == '+':
                trick_val = tricks
            elif sign == '=':
                trick_val = 0
            else:
                trick_val = -tricks

        decl_var = tk.StringVar(value=decl_init or '')
        level_var = tk.StringVar(value=level_init)
        suit_var = tk.StringVar(value=suit_init)
        trick_str = tk.StringVar(value=str(trick_val) if trick_val is not None else '')

        def _update_preview():
            parts = [decl_var.get(), level_var.get(), suit_var.get()]
            p = ''.join(x for x in parts if x)
            tv = trick_str.get()
            if tv:
                try:
                    n = int(tv)
                    if n == 0:
                        p += '='
                    elif n > 0:
                        p += '+' + str(n)
                    else:
                        p += str(n)
                except ValueError:
                    pass
            preview_var.set(p)

        _update_preview()

        header = ttk.Frame(frame)
        header.pack(fill='x', pady=(0, 6))
        ttk.Label(header, text=f'第 {board_num} 副牌  第 {table_num} 桌', font=('', 11, 'bold')).pack(side='left')
        if use_std:
            ttk.Label(header, text=f'标准: {use_std}', foreground='#606060').pack(side='left', padx=10)

        contract_frame = ttk.LabelFrame(frame, text='定约（可只选定约不输赢）', padding=6)
        contract_frame.pack(fill='x', pady=(0, 6))

        ttk.Label(contract_frame, textvariable=preview_var, font=('', 12, 'bold'), foreground='#3060a0'
                  ).grid(row=0, column=0, columnspan=15, sticky='w', pady=(0, 4))

        ttk.Label(contract_frame, text='庄家').grid(row=1, column=0, sticky='w')
        for i, d in enumerate(['N', 'E', 'S', 'W']):
            ttk.Radiobutton(contract_frame, text=d, value=d, variable=decl_var,
                            command=_update_preview).grid(row=1, column=1 + i)

        ttk.Label(contract_frame, text='阶数').grid(row=2, column=0, sticky='w')
        for i in range(7):
            ttk.Button(contract_frame, text=str(i + 1), width=3,
                       command=lambda v=str(i + 1): (level_var.set(v), _rebuild_tricks(), _update_preview())
                       ).grid(row=2, column=1 + i)

        ttk.Label(contract_frame, text='花色').grid(row=3, column=0, sticky='w')
        suits = [('♠', 'S'), ('♥', 'H'), ('♦', 'D'), ('♣', 'C'), ('NT', 'NT')]
        for i, (sym, code) in enumerate(suits):
            ttk.Button(contract_frame, text=sym, width=3,
                       command=lambda c=code: (suit_var.set(c), _update_preview())
                       ).grid(row=3, column=1 + i)

        tricks_frame_holder = ttk.Frame(contract_frame)
        tricks_frame_holder.grid(row=4, column=0, columnspan=15, sticky='w')

        def _rebuild_tricks():
            for w in tricks_frame_holder.winfo_children():
                w.destroy()
            ttk.Label(tricks_frame_holder, text='赢输').pack(side='left')
            try:
                lv = int(level_var.get())
            except ValueError:
                lv = 1
            max_down = lv + 6
            max_make = 7 - lv
            trick_vals = []
            for n in range(-max_down, 0):
                trick_vals.append((str(n), str(n)))
            trick_vals.append(('=', '0'))
            for n in range(1, max_make + 1):
                trick_vals.append(('+' + str(n), str(n)))
            for label, raw in trick_vals:
                ttk.Button(tricks_frame_holder, text=label, width=3,
                           command=lambda val=raw: (trick_str.set(val), _update_preview())
                           ).pack(side='left', padx=1)

        _rebuild_tricks()

        reset_row = ttk.Frame(contract_frame)
        reset_row.grid(row=5, column=0, columnspan=15, sticky='w', pady=(4, 0))
        ttk.Button(reset_row, text='清除定约',
                   command=lambda: (decl_var.set(''), level_var.set(''), suit_var.set(''),
                                    trick_str.set(''), _rebuild_tricks(), _update_preview())
                   ).pack(side='left', padx=2)
        if use_std:
            def _load_std():
                p = parse_result_string(use_std)
                if p:
                    decl_var.set(p['declarer'])
                    level_var.set(str(p['level']))
                    suit_var.set(p['suit'])
                    if p.get('has_result'):
                        s = p['sign']; t = p['tricks']
                        trick_str.set(str(t) if s == '+' else ('0' if s == '=' else str(-t)))
                    else:
                        trick_str.set('')
                    _rebuild_tricks()
                    _update_preview()
            ttk.Button(reset_row, text='用标准结果', command=_load_std).pack(side='left', padx=2)

        lead_frame = ttk.LabelFrame(frame, text='首引牌张', padding=6)
        lead_frame.pack(fill='x', pady=(0, 6))

        lead_preview = ttk.Label(lead_frame, textvariable=lead_var, font=('', 11, 'bold'), foreground='#c02020')
        lead_preview.grid(row=0, column=0, columnspan=14, sticky='w', pady=(0, 4))

        ranks = ['A', 'K', 'Q', 'J', '10', '9', '8', '7', '6', '5', '4', '3', '2']
        suit_rows = [('♠', 'S', '#1a1a1a'), ('♥', 'H', '#c02020'),
                     ('♦', 'D', '#c07020'), ('♣', 'C', '#1a6030')]

        for r_idx, (sym, code, color) in enumerate(suit_rows):
            ttk.Label(lead_frame, text=sym, font=('', 12, 'bold'), foreground=color,
                      width=2, anchor='center').grid(row=1 + r_idx, column=0)
            for c_idx, rank in enumerate(ranks):
                card_val = code + rank
                tk.Button(lead_frame, text=rank, width=4, height=1,
                          bg='#e8e8e8', activebackground='#d0d0d0', fg=color,
                          command=lambda v=card_val: lead_var.set(v)
                          ).grid(row=1 + r_idx, column=1 + c_idx, padx=1, pady=1)

        lead_btn_row = ttk.Frame(lead_frame)
        lead_btn_row.grid(row=5, column=0, columnspan=14, sticky='w', pady=(4, 0))
        ttk.Button(lead_btn_row, text='清除首引', command=lambda: lead_var.set('')).pack(side='left', padx=2)

        btn_bar = ttk.Frame(frame)
        btn_bar.pack(fill='x', pady=(6, 0))

        def close(contract_val=None, lead_val=None):
            if getattr(self, '_table_edit_entry', None) is tlp:
                self._table_edit_entry = None
            tlp.grab_release()
            tlp.destroy()
            if contract_val is not None or lead_val is not None:
                row_apply_fn(contract_val, lead_val)

        def _commit():
            p = preview_var.get().strip()
            l = lead_var.get().strip()
            close(p, l)

        ttk.Button(btn_bar, text='确定', width=10, command=_commit).pack(side='left', padx=4)
        ttk.Button(btn_bar, text='取消', width=10, command=lambda: close()).pack(side='left', padx=4)

        try:
            tlp.geometry(f'+{px}+{py}')
        except Exception:
            pass

        tlp.bind('<Escape>', lambda e: close())
        tlp.bind('<Return>', lambda e: _commit())

    def _refresh_table_row(self, table_num, board_num):
        self._refresh_table_tree_row(table_num, board_num)

    def _edit_board_entry(self, table_num):
        self._cancel_pending_lead_ok()
        sel_tree = self._table_trees.get(table_num)
        if not sel_tree:
            return
        sel = sel_tree.selection()
        if not sel:
            return
        board_num = int(sel[0])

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
            ci = r.get('contract_input', '')
            lok_val = r.get('lead_ok')

            row_data = self.data['boards'].setdefault(board_num, {}).setdefault('table_rows', {}).setdefault(table_num, {})
            row_data['contract_input'] = ci
            row_data['lead'] = r.get('lead', '')
            row_data['lead_ok'] = lok_val
            row_data['remark'] = r.get('remark', '')

            parsed = parse_result_string(ci) if ci else None
            if parsed:
                pure = parsed['pure_contract']
                correct = 0
                if std_text:
                    std_contracts = []
                    for part in re.split(r'[,/;]', std_text):
                        part = part.strip().upper()
                        if part:
                            p = parse_result_string(part)
                            if p:
                                std_contracts.append(p['pure_contract'])
                    correct = 1 if pure in std_contracts else 0
                row_data['contract_correct'] = correct

                if parsed.get('has_result'):
                    sign = parsed['sign']
                    tricks = parsed['tricks']
                    if sign == '+':
                        trick_diff = tricks
                    elif sign == '=':
                        trick_diff = 0
                    else:
                        trick_diff = -tricks
                    s = calc_score(parsed['level'], parsed['suit'], trick_diff)
                    if parsed['declarer'] in ('E', 'W'):
                        s = -s
                    row_data['actual_score'] = s
                else:
                    row_data['actual_score'] = None
            else:
                row_data['actual_score'] = None
                row_data['contract_correct'] = None

            self._recalc_board_scores(board_num)

    def _save(self):
        lead_penalty = self.cfg.get('lead_penalty_imp', 1) if self.cfg else 1
        track_lead = self.cfg.get('track_opening_lead', False) if self.cfg else False
        bonus = self.contract_correct_bonus
        self.data['contract_correct_bonus'] = bonus

        self._sync_penalties()

        tables = self.data['tables']
        boards_data = self.data['boards']

        board_sums = self._compute_board_sums()
        lead_errors_per_table = {tn: {'N': 0, 'S': 0, 'E': 0, 'W': 0} for tn in range(1, self.tables_count + 1)}
        lead_total_per_table = {tn: {'N': 0, 'S': 0, 'E': 0, 'W': 0} for tn in range(1, self.tables_count + 1)}
        bad_hand_adj = {tn: [0, 0] for tn in range(1, self.tables_count + 1)}
        contract_bonus_adj = {tn: [0, 0] for tn in range(1, self.tables_count + 1)}
        manual_penalty_adj = self._parse_manual_penalties()

        for bn in range(1, self.boards_count + 1):
            board_info = boards_data.get(bn, {})
            table_rows = board_info.get('table_rows', {})
            for tn in range(1, self.tables_count + 1):
                row = table_rows.get(tn, {})
                if row.get('skip'):
                    continue
                lok = row.get('lead_ok')
                ci = row.get('contract_input', '')
                decl = ci[0] if ci and ci[0] in 'NESW' else ''
                if decl:
                    from .pbn_reader import lead_seat
                    lead_pos = lead_seat(decl)
                    if track_lead and lok in ('ok', 'err'):
                        lead_total_per_table[tn][lead_pos] += 1
                if track_lead and lok == 'err':
                    if decl:
                        lead_errors_per_table[tn][lead_pos] += 1
                if self._is_three_table(tn):
                    continue
                if lok == 'bad_hand':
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

        try:
            wb = load_workbook(self.data['path'])
        except Exception:
            wb = Workbook()

        for sn in list(wb.sheetnames):
            ws = wb[sn]
            if sn == '成绩' or sn.isdigit():
                wb.remove(ws)

        lok_write_map = {'ok': '正确', 'err': '错误', 'bad_hand': '手外'}

        board_max_col = 9 if track_lead else 8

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
            if track_lead:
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

                if track_lead and lok_val == 'err' and lead_val:
                    ci_save = row_data.get('contract_input', '')
                    if ci_save and ci_save[0] in 'NESW':
                        decl = ci_save[0]
                        lead_pos = lead_seat(decl)
                        lead_name = tables[tn - 1].get(
                            {'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[lead_pos], '') or ''
                        if lead_name:
                            lead_val = lead_val + ' ' + lead_name
                ws.cell(tn + 1, 7, lead_val)

                if lok_val == 'bad_hand' or (track_lead and lok_val == 'err'):
                    if lead_val:
                        ws.cell(tn + 1, 7).font = Font(size=BOARD_FONT_SIZE, color='FFFF0000')

                cc = row_data.get('contract_correct')
                if cc is not None:
                    ws.cell(tn + 1, 8, 1 if cc in ('正确', True, 1) else 0)

                if track_lead and lok_val:
                    ws.cell(tn + 1, 9, lok_write_map.get(lok_val, ''))

            for letter, width in BOARD_COL_WIDTHS.items():
                ws.column_dimensions[letter].width = width
            center = Alignment(horizontal='center', vertical='center')
            for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=board_max_col):
                for cell in row:
                    cell.alignment = center
                    if cell.font.size != BOARD_FONT_SIZE:
                        cell.font = Font(size=BOARD_FONT_SIZE, name=cell.font.name or '等线', bold=cell.font.bold)

        grade_ws = wb.create_sheet(title='成绩', index=0)
        headers = ['桌号', '北', '南', '东', '西',
                   '南北IMP', '东西IMP', '南北调整分', '东西调整分',
                   '南北VP', '东西VP', '完成牌数', '结算副数',
                   '起始牌号']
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

            if track_lead:
                lead_err = lead_errors_per_table.get(tn, {'N': 0, 'S': 0, 'E': 0, 'W': 0})
                ns_lead_total = (lead_err.get('N', 0) + lead_err.get('S', 0)) * lead_penalty
                ew_lead_total = (lead_err.get('E', 0) + lead_err.get('W', 0)) * lead_penalty
            else:
                ns_lead_total = ew_lead_total = 0

            bh = bad_hand_adj.get(tn, [0, 0])
            cb = contract_bonus_adj.get(tn, [0, 0])
            mp = manual_penalty_adj.get(tn, [0, 0])
            total_ns_adj = ns_adj + bh[0] + cb[0] + mp[0]
            total_ew_adj = ew_adj + bh[1] + cb[1] + mp[1]
            ns_final = ns_imp_sum + total_ns_adj - ns_lead_total
            ew_final = ew_imp_sum + total_ew_adj - ew_lead_total

            settle_boards = table_info.get('settle_boards', completed) if table_info.get('_settle_manual') else completed
            table_info['settle_boards'] = settle_boards

            is_three = sum(1 for k in ('north', 'south', 'east', 'west') if str(table_info.get(k, '') or '').strip()) == 3
            if settle_boards <= 0 or is_three:
                ns_final_val = ew_final_val = None
                ns_vp_val = ew_vp_val = None
                ns_adj_val = ew_adj_val = None
                settle_val = None
            else:
                ns_adj_val = total_ns_adj
                ew_adj_val = total_ew_adj
                settle_val = settle_boards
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
            grade_ws.cell(r, 8, ns_adj_val)
            grade_ws.cell(r, 9, ew_adj_val)
            grade_ws.cell(r, 10, round(ns_vp_val, 2) if ns_vp_val is not None else None)
            grade_ws.cell(r, 11, round(ew_vp_val, 2) if ew_vp_val is not None else None)
            grade_ws.cell(r, 12, completed)
            grade_ws.cell(r, 13, settle_val)
            grade_ws.cell(r, 14, table_info.get('start_board', '') or '')

        penalty_row = self.tables_count + 2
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
        if track_lead:
            grade_ws.cell(header_offset, 6, '首引错误数')
            grade_ws.cell(header_offset, 7, '首引总次数')

        positions = ['N', 'S', 'E', 'W']
        for p_idx, pos in enumerate(positions):
            for tn in range(1, self.tables_count + 1):
                table_info = tables[tn - 1] if tn - 1 < len(tables) else {}
                name = table_info.get({'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[pos], '') or ''
                if not name:
                    continue

                seat_names = {}
                for p in positions:
                    nm = table_info.get({'N': 'north', 'S': 'south', 'E': 'east', 'W': 'west'}[p], '') or ''
                    if str(nm).strip():
                        seat_names[p] = str(nm).strip()
                is_three_save = len(seat_names) == 3
                sb_str = str(table_info.get('start_board', '') or '').strip()
                has_rot_save = is_three_save and sb_str.isdigit()

                declarer_count = ''
                contract_ok_count = ''
                lead_err = ''
                lead_total = ''

                if not is_three_save:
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
                    if track_lead:
                        lead_err = lead_errors_per_table.get(tn, {}).get(pos, 0) or 0
                        lead_total = lead_total_per_table.get(tn, {}).get(pos, 0) or 0

                elif has_rot_save:
                    from .rotation import simulate_rotation
                    from .pbn_reader import lead_seat
                    init_seats_save = {'N': None, 'E': None, 'S': None, 'W': None}
                    init_seats_save.update(seat_names)
                    try:
                        rot_save = simulate_rotation(init_seats_save, int(sb_str), self.boards_count)
                    except Exception:
                        rot_save = []
                    declarer_count = 0
                    contract_ok_count = 0
                    lead_err = 0 if track_lead else ''
                    lead_total = 0 if track_lead else ''
                    for entry in rot_save:
                        bn = entry['board']
                        if bn < 1 or bn > self.boards_count:
                            continue
                        row = boards_data.get(bn, {}).get('table_rows', {}).get(tn, {})
                        if row.get('skip'):
                            continue
                        ci = row.get('contract_input', '')
                        lok = row.get('lead_ok')
                        decl_seat = ci[0] if ci and ci[0] in 'NESW' else ''
                        if decl_seat and entry.get(decl_seat) == name:
                            declarer_count += 1
                            if row.get('contract_correct') in ('正确', 1):
                                contract_ok_count += 1
                        if track_lead:
                            lp = lead_seat(decl_seat) if decl_seat else ''
                            if lp and entry.get(lp) == name:
                                if lok == 'err':
                                    lead_err += 1
                                if lok in ('ok', 'err'):
                                    lead_total += 1

                else:
                    manual = table_info.get('_manual_pstats', {})
                    if name in manual:
                        declarer_count = manual[name].get('declarer', '')
                        contract_ok_count = manual[name].get('contract_ok', '')
                        lead_err = manual[name].get('lead_err', '')
                        lead_total = manual[name].get('lead_total', '')

                correct_rate = None
                if isinstance(declarer_count, int) and isinstance(contract_ok_count, int) and declarer_count > 0:
                    correct_rate = round(contract_ok_count / declarer_count, 2)

                r = header_offset + 1 + p_idx * pstats_group_size + (tn - 1)
                grade_ws.cell(r, 2, name)
                grade_ws.cell(r, 3, declarer_count if declarer_count != '' else None)
                grade_ws.cell(r, 4, contract_ok_count if contract_ok_count != '' else None)
                if correct_rate is not None:
                    grade_ws.cell(r, 5, correct_rate)
                elif isinstance(declarer_count, int) and declarer_count == 0:
                    grade_ws.cell(r, 5, '')
                if track_lead:
                    grade_ws.cell(r, 6, lead_err if lead_err != '' else None)
                    grade_ws.cell(r, 7, lead_total if lead_total != '' else None)

        bonus_row = grade_ws.max_row + 2
        grade_ws.cell(bonus_row, 1, '定约正确加分: %d' % bonus)
        grade_ws.merge_cells(start_row=bonus_row, start_column=1, end_row=bonus_row, end_column=12)

        if self.pbn_path:
            pbn_row = bonus_row + 1
            grade_ws.cell(pbn_row, 1, '牌型表文件: %s' % self.pbn_path)
            grade_ws.merge_cells(start_row=pbn_row, start_column=1, end_row=pbn_row, end_column=12)

        for letter, width in GRADE_COL_WIDTHS.items():
            grade_ws.column_dimensions[letter].width = width
        center = Alignment(horizontal='center', vertical='center')
        for row in grade_ws.iter_rows(min_row=1, max_row=grade_ws.max_row, max_col=grade_ws.max_column):
            for cell in row:
                cell.alignment = center
                cell.font = Font(size=GRADE_FONT_SIZE, name=cell.font.name or '等线', bold=cell.font.bold)

        thin = Side(style='thin')
        thin_border = Border(left=thin, right=thin, top=thin, bottom=thin)
        main_table_end = self.tables_count + 1
        for r in range(1, main_table_end + 1):
            for c in range(1, 15):
                grade_ws.cell(r, c).border = thin_border

        pstats_end = header_offset + 1 + 4 * pstats_group_size
        for r in range(header_offset, pstats_end):
            for c in range(2, 8):
                grade_ws.cell(r, c).border = thin_border

        match_path = self.data['path']
        try:
            if os.path.exists(match_path):
                os.remove(match_path)
            wb.save(match_path)
        except Exception as e:
            messagebox.showerror('保存失败', str(e))
            return

        self.lift()
        self.focus_set()
        messagebox.showinfo('保存成功', '已保存到:\n%s' % match_path)
        self.lift()
        self.focus_set()

    def _save_and_sync(self):
        self._save()
        try:
            from src.score_summary import sync_score_summary
            sync_score_summary(self.project_dir, match_num=self.match_number)
            parent = self.master
            if hasattr(parent, '_refresh_all_tabs'):
                try:
                    parent._refresh_all_tabs()
                except Exception:
                    pass
            self.lift()
            self.focus_set()
            messagebox.showinfo('保存并同步', 'match%d 已保存\n汇总表已同步' % self.match_number)
            self.lift()
            self.focus_set()
        except Exception as e:
            self.lift()
            self.focus_set()
            messagebox.showerror('同步失败', '保存成功但同步汇总表时出错:\n%s' % e)
            self.lift()
            self.focus_set()

    def _pbn_status_text(self):
        if not self.pbn_path:
            return '（未加载牌型表）'
        fname = os.path.basename(self.pbn_path)
        count = len(self.pbn_boards)
        return '当前: %s  (%d 副牌)' % (fname, count)

    def _check_and_rotate_pbn(self, boards, pbn_path=None):
        """两阶段对齐检查：Dealer → Declarer。
        发现任意问题弹窗让用户确认是否旋转，确认则原地修复并写回 pbn。"""
        from . import pbn_reader as pbn
        issues = pbn.find_alignment_issues(boards)
        dealer_issues = issues['dealer']
        declarer_issues = issues['declarer']
        if not dealer_issues and not declarer_issues:
            return boards

        parts = []
        if dealer_issues:
            lines = '、'.join('牌%d(%s→%s)' % m for m in dealer_issues[:5])
            if len(dealer_issues) > 5:
                lines += ' 等 %d 副' % len(dealer_issues)
            parts.append('发牌人（Dealer）: %d 副不一致\n  %s' % (len(dealer_issues), lines))
        if declarer_issues:
            lines = '、'.join('牌%d(Dealer=%s, 计算庄位=%s)' % m for m in declarer_issues[:5])
            if len(declarer_issues) > 5:
                lines += ' 等 %d 副' % len(declarer_issues)
            parts.append('庄家（Declarer≠Dealer）: %d 副不一致\n  %s' % (len(declarer_issues), lines))

        confirm = messagebox.askyesno(
            '牌例对齐检查',
            'PBN 文件中有对齐问题：\n\n%s\n\n是否自动旋转牌例使其符合迷你桥牌默认位置？' % '\n\n'.join(parts)
        )
        if confirm:
            d_count, c_count = pbn.fix_boards_alignment(boards)
            if pbn_path and (d_count > 0 or c_count > 0):
                try:
                    pbn.write_boards_to_pbn(boards, pbn_path)
                except Exception:
                    pass
            msg_parts = []
            if d_count: msg_parts.append('发牌人 %d 副' % d_count)
            if c_count: msg_parts.append('庄家 %d 副' % c_count)
            messagebox.showinfo('对齐完成', '已旋转 %s，现在所有牌的发牌人和庄家都符合默认位置。' % '、'.join(msg_parts))
        return boards

    def _manual_load_pbn(self):
        import tkinter.filedialog as _filedialog
        import os as _os
        initial_dir = _os.path.join(self.project_dir, '牌型表')
        if not _os.path.isdir(initial_dir):
            initial_dir = self.project_dir
        pbn_path = _filedialog.askopenfilename(
            title='选择 PBN 牌型文件',
            initialdir=initial_dir,
            filetypes=[('PBN 文件', '*.pbn'), ('所有文件', '*.*')]
        )
        if not pbn_path:
            return
        from . import pbn_reader as pbn
        try:
            new_boards = pbn.parse_pbn_file(pbn_path)
        except Exception as e:
            messagebox.showerror('加载失败', str(e))
            return
        if not new_boards:
            messagebox.showwarning('文件为空', '该 PBN 文件没有有效的牌型数据。')
            return
        self._check_and_rotate_pbn(new_boards, pbn_path)
        self.pbn_path = pbn_path
        self.pbn_boards = new_boards
        self.data['pbn_path'] = pbn_path
        self.pbn_status_label.config(text=self._pbn_status_text())
        self._auto_detect_bad_hand()
        self._refresh_grade()

    def _gen_board_table(self):
        import os as _os
        import tkinter.filedialog as _filedialog
        from . import project as p
        from . import pbn_reader as pbn

        board_dir = _os.path.join(self.project_dir, '牌型表')
        _os.makedirs(board_dir, exist_ok=True)

        pbn_path = None
        if self.pbn_path and _os.path.isfile(self.pbn_path):
            pbn_path = self.pbn_path
        else:
            auto = pbn.pbn_path_for_match(self.project_dir, self.match_number)
            if auto:
                pbn_path = auto

        if not pbn_path:
            pbn_path = _filedialog.askopenfilename(
                title='未找到 PBN 文件，请选择',
                initialdir=board_dir,
                filetypes=[('PBN 文件', '*.pbn'), ('所有文件', '*.*')]
            )
            if not pbn_path:
                return

        try:
            pbn_boards = pbn.parse_pbn_file(pbn_path)
            self._check_and_rotate_pbn(pbn_boards, pbn_path)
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
                pbn_track_lead = self.cfg.get('track_opening_lead', False) if self.cfg else False
                pbn_headers = ['桌号', '分数', '标准分', '分差', 'IMP', '', '首引', '定约正确']
                if pbn_track_lead:
                    pbn_headers.append('首引检查')
                for b in range(1, total_boards + 1):
                    if b not in existing:
                        ws = _wb.create_sheet(title=str(b))
                        for c, h in enumerate(pbn_headers, 1):
                            ws.cell(row=1, column=c, value=h)
                _wb.save(match_path)

            board_xlsx_path, count = p.generate_board_table(self.project_dir, self.match_number, pbn_path)
        except Exception as e:
            messagebox.showerror('生成失败', str(e))
            return

        try:
            _os.startfile(board_xlsx_path)
        except Exception:
            pass

        self.data = load_match_data(self.project_dir, self.match_number) or self.data
        self.boards_count = len(self.data['boards'])
        self.pbn_path = pbn_path
        self.pbn_boards = pbn_boards
        self.count_labels['boards'].config(text='牌数: %d' % self.boards_count)
        self.pbn_status_label.config(text=self._pbn_status_text())

        self._refresh_standard_tab()
        self._refresh_table_tabs()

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

    def _refresh_table_tabs(self):
        for tn, tree in self._table_trees.items():
            existing = set(tree.get_children())
            for bn_str in list(existing):
                bn = int(bn_str)
                if bn > self.boards_count:
                    tree.delete(bn_str)
            for bn in range(1, self.boards_count + 1):
                bn_str = str(bn)
                if bn_str in existing:
                    continue
                declarer = declarer_by_board(bn)
                board_data = self.data['boards'].get(bn, {})
                row_data = board_data.get('table_rows', {}).get(tn, {})
                tag = 'odd' if (bn - 1) % 2 == 1 else 'even'
                tree.insert('', 'end', iid=bn_str, values=(
                    bn, declarer,
                    self._num_display(row_data.get('actual_score')),
                    self._num_display(row_data.get('score_diff')),
                    self._num_display(row_data.get('imp')),
                    row_data.get('contract_input', '') or '',
                    '',
                    self._correct_display(row_data.get('contract_correct', '')),
                    row_data.get('lead', '') or '',
                    {'ok': '✓', 'err': '✗', 'bad_hand': '手外'}.get(row_data.get('lead_ok') or '', ''),
                ), tags=(tag,))