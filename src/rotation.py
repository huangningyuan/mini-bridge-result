PARTNER = {'N': 'S', 'S': 'N', 'E': 'W', 'W': 'E'}
SEATS = ['N', 'E', 'S', 'W']


def declarer_of(board):
    """Fixed mini-bridge declarer: board n -> ['N','E','S','W'][(n-1) % 4].
    Board 1=N, 2=E, 3=S, 4=W, 5=N, ..."""
    return SEATS[(board - 1) % 4]


def empty_seat_of(board):
    """Three-player table: the empty seat (dummy's seat)."""
    return PARTNER[declarer_of(board)]


def simulate_rotation(init_seats, start_board, total_boards):
    """
    Simulate the 3-player table rotation and produce per-board seat info
    for every board in 1..total_boards.

    init_seats: dict like {'N': '张三', 'E': '李四', 'S': None, 'W': '王五'}
                Describes who sits where at board == start_board.
    start_board: the board number this table STARTS playing from
    total_boards: total boards in the match

    Rotation is run forward from start_board and keeps wrapping around
    until all boards 1..total_boards have been recorded.

    Returns a list of dicts, one per board 1..total_boards.
    Each dict: {'board': n, 'declarer': D, 'empty': F, 'N': name or None, 'E': ..., 'S': ..., 'W': ...}
    """
    people = dict(init_seats)
    result = []
    seen = set()

    n = start_board
    safety = 0
    while len(seen) < total_boards and safety < total_boards * 10:
        safety += 1
        D = declarer_of(n)
        F_cur = PARTNER[D]
        D_next = declarer_of(n + 1)
        F_next = PARTNER[D_next]

        b = ((n - 1) % total_boards) + 1
        if b not in seen:
            seen.add(b)
            result.append({
                'board': b,
                'declarer': D,
                'empty': F_cur,
                'N': people.get('N'),
                'E': people.get('E'),
                'S': people.get('S'),
                'W': people.get('W'),
            })

        if F_next != F_cur:
            mover = people.get(F_next)
            if mover:
                people[F_cur] = mover
                people[F_next] = None

        n += 1

    result.sort(key=lambda e: e['board'])
    return result


def get_player_at(rotation_result, board, person_name):
    """Return which seat the given person is sitting at on the given board."""
    for entry in rotation_result:
        if entry['board'] == board:
            for seat in SEATS:
                if entry[seat] == person_name:
                    return seat
            return None
    return None


def get_declarer_seat(rotation_result, board):
    """Return the declarer seat for a given board."""
    for entry in rotation_result:
        if entry['board'] == board:
            return entry['declarer']
    return None