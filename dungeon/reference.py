"""Reference implementation of the Excel Dungeon rules in plain Python.

The workbook's formulas must give exactly the same results as this file;
tests/check.py compares the two on many move sequences.
"""

from collections import deque

ROWS, COLS = 14, 24
START_HP, MAX_HP = 10, 12
STRENGTH = {"g": 2, "o": 4}  # HP lost when you fight it
PICKUPS = "$k+^"  # used up the first time you step on them
BLOCKERS = "goD"  # cleared the first time you beat or unlock them
DIRS = {"U": (-1, 0), "D": (1, 0), "L": (0, -1), "R": (0, 1)}


def load_map(path):
    with open(path, encoding="utf-8") as f:
        rows = [line.rstrip("\n") for line in f if line.strip()]
    if len(rows) != ROWS or any(len(r) != COLS for r in rows):
        raise ValueError(f"map must be {ROWS} rows of {COLS} characters")
    return rows


def find(grid, ch):
    for r, row in enumerate(grid, 1):
        c = row.find(ch)
        if c >= 0:
            return r, c + 1
    raise ValueError(f"no {ch!r} on the map")


def new_state(grid):
    r, c = find(grid, "@")
    return {
        "r": r, "c": c, "hp": START_HP, "gold": 0, "keys": 0, "won": False,
        "turn": 0, "visited": {(r, c)}, "cleared": set(), "msg": "Find the stairs (>)",
    }


def tile_now(grid, st, r, c):
    t = grid[r - 1][c - 1]
    if t in PICKUPS and (r, c) in st["visited"]:
        return "."
    if t in BLOCKERS and (r, c) in st["cleared"]:
        return "."
    if t == "@":
        return "."
    return t


def step(grid, st, move):
    """Apply one move (U, D, L, R; anything else is ignored). Returns new state."""
    st = {**st, "visited": set(st["visited"]), "cleared": set(st["cleared"])}
    move = move.upper()
    if move not in DIRS or st["hp"] <= 0 or st["won"]:
        return st
    dr, dc = DIRS[move]
    tr, tc = st["r"] + dr, st["c"] + dc
    t = tile_now(grid, st, tr, tc)
    st["turn"] += 1
    if t == "#":
        st["msg"] = "A wall."
    elif t in "go":
        st["hp"] -= STRENGTH[t]
        st["cleared"].add((tr, tc))
        name = "goblin" if t == "g" else "orc"
        st["msg"] = f"You beat the {name} and lose {STRENGTH[t]} HP."
    elif t == "D":
        if st["keys"] > 0:
            st["keys"] -= 1
            st["cleared"].add((tr, tc))
            st["msg"] = "You unlock the door."
        else:
            st["msg"] = "Locked. Find a key."
    else:
        st["r"], st["c"] = tr, tc
        st["visited"].add((tr, tc))
        if t == "$":
            st["gold"] += 10
            st["msg"] = "+10 gold."
        elif t == "k":
            st["keys"] += 1
            st["msg"] = "You pick up a key."
        elif t == "+":
            st["hp"] = min(MAX_HP, st["hp"] + 4)
            st["msg"] = "A potion: +4 HP."
        elif t == "^":
            st["hp"] -= 3
            st["msg"] = "A trap! -3 HP."
        elif t == ">":
            st["won"] = True
            st["msg"] = "You escape the dungeon!"
        else:
            st["msg"] = ""
    if st["hp"] <= 0:
        st["msg"] = "You died."
    return st


def run(grid, moves):
    st = new_state(grid)
    for m in moves:
        st = step(grid, st, m)
    return st


def path(grid, a, b, avoid="#goD^"):
    """Shortest list of moves from a to b over tiles not in avoid (BFS)."""
    prev = {a: None}
    q = deque([a])
    while q:
        cur = q.popleft()
        if cur == b:
            break
        for m, (dr, dc) in DIRS.items():
            n = (cur[0] + dr, cur[1] + dc)
            if not (1 <= n[0] <= ROWS and 1 <= n[1] <= COLS) or n in prev:
                continue
            if grid[n[0] - 1][n[1] - 1] in avoid and n != b:
                continue
            prev[n] = (cur, m)
            q.append(n)
    if b not in prev:
        return None
    out = []
    cur = b
    while prev[cur]:
        cur, m = prev[cur]
        out.append(m)
    return "".join(reversed(out))


def engine_rows(grid, moves, max_moves):
    """What each row of the workbook's Engine sheet should show, as a list of
    dicts keyed by column letter. Row 0 is the start state. Used to store
    cached results in the .xlsx and to test the formulas cell by cell."""
    st = new_state(grid)
    rows = [{"R": st["r"], "S": st["c"], "M": st["hp"], "N": 0, "O": 0, "P": False, "Q": 0,
             "U": "", "V": "", "W": st["msg"]}]
    positions = [(st["r"], st["c"])]
    clears = []
    for i in range(1, max_moves + 1):
        mv = moves[i - 1].upper() if i <= len(moves) else ""
        dr, dc = DIRS.get(mv, (0, 0))
        tr, tc = st["r"] + dr, st["c"] + dc
        raw = grid[tr - 1][tc - 1] if mv in DIRS else ""
        seen = (tr, tc) in positions
        cleared = (tr, tc) in clears
        if raw == "":
            now = ""
        elif raw == "@" or (raw in PICKUPS and seen) or (raw in BLOCKERS and cleared):
            now = "."
        else:
            now = raw
        active = raw != "" and st["hp"] > 0 and not st["won"]
        if not active:
            act = ""
        elif now == "#":
            act = "wall"
        elif now in ("g", "o"):
            act = "fight"
        elif now == "D":
            act = "unlock" if st["keys"] > 0 else "locked"
        else:
            act = "move"
        new = step(grid, st, mv) if active else st
        row = {"B": mv, "C": dr, "D": dc, "E": tr, "F": tc, "G": raw, "H": seen, "I": cleared, "J": now,
               "K": active, "L": act, "M": new["hp"], "N": new["gold"], "O": new["keys"], "P": new["won"],
               "Q": new["turn"], "R": new["r"], "S": new["c"],
               "U": tr if act in ("fight", "unlock") else "", "V": tc if act in ("fight", "unlock") else "",
               "W": new["msg"]}
        rows.append(row)
        positions.append((new["r"], new["c"]))
        if act in ("fight", "unlock"):
            clears.append((tr, tc))
        st = new
    return rows


def view(grid, st, fog=True):
    """The map as the Dungeon sheet shows it (fog=True) or the Speedrun sheet (fog=False)."""
    out = []
    for r in range(1, ROWS + 1):
        line = []
        for c in range(1, COLS + 1):
            if (r, c) == (st["r"], st["c"]):
                line.append("@")
            elif fog and not any(abs(r - vr) <= 2 and abs(c - vc) <= 2 for vr, vc in st["visited"]):
                line.append(" ")
            else:
                line.append(tile_now(grid, st, r, c))
        out.append("".join(line))
    return out
