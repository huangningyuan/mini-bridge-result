import sys
import os

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook, load_workbook

from src.formats import strip_excel_tables
from src.gui_project import ProjectWindow

BASE = os.path.dirname(os.path.abspath(__file__))
PATH = os.path.join(BASE, 'summary.xlsx')


def build_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = '课堂打牌'
    ws.append(['排名', '牌手1', '牌手2', '平均VP', '搭档次数', 2, 3])
    ws.append([1, 'A', 'B', 15.0, 2, 14, 16])
    ws.append([2, 'C', 'D', 12.0, 2, 10, 14])
    ws.append([3, 'E', 'F', 10.0, 2, 8, 12])
    ws.append([None, 'G', 'H', None, 2, 12, 14])
    ws.append([None, 'I', 'J', None, 2, 5, 5])
    wb.save(PATH)


def dump(tag):
    wb = load_workbook(PATH, data_only=True)
    ws = wb['课堂打牌']
    print('--- %s (max_row=%d) ---' % (tag, ws.max_row))
    for r in range(1, ws.max_row + 1):
        print(r, [ws.cell(r, c).value for c in range(1, 8)])
    wb.close()


class Stub:
    def _get_summary_path(self):
        return PATH


def main():
    build_excel()
    dump('初始')

    row_data = {
        'row': 5,
        'p1': 'G', 'p2': 'H',
        'avg': None,
        'match_vals': {2: 12, 3: 14},
    }

    wb = load_workbook(PATH)
    strip_excel_tables(wb)
    ws = wb['课堂打牌']
    excel_row = row_data['row']
    vp_vals = [v for v in row_data['match_vals'].values() if v is not None]
    new_avg = round(sum(vp_vals) / len(vp_vals), 2)
    ws.cell(excel_row, 4).value = new_avg
    wb.save(PATH)
    wb.close()
    print('写入 D%d = %s' % (excel_row, new_avg))

    ProjectWindow._resort_and_rank_play(Stub())

    dump('重排后')


if __name__ == '__main__':
    main()