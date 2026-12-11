"""The test games, shared by tests/check.py (LibreOffice and the mini evaluator) and tests/excel_check.py (real Excel),
so every engine is tested on the same moves."""
import os
import random
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

import build_workbook  # noqa: E402
from dungeon.reference import COLS, ROWS, new_state, path, step  # noqa: E402

DEATH = "DDDRRRRRUUURRRRDDDDRRRDDLLLLLUUDDRRRRRDDDRRURRDDDLLLLLLUUULLLDDLDLLL"


def random_game(grid, rng, length):
    """A walk that heads for random squares, so it fights, unlocks, dies and wins."""
    hazards = [(r + 1, c + 1) for r in range(ROWS) for c in range(COLS) if grid[r][c] in "go^Dk+"]
    st, moves = new_state(grid), ""
    greedy = "#+" if rng.random() < 0.5 else "#"  # half the walks never drink potions
    while len(moves) < length and st["hp"] > 0 and not st["won"]:
        if rng.random() < 0.15:
            m = rng.choice("UDLRx ")
            moves += m
            st = step(grid, st, m)
            continue
        if rng.random() < 0.5:
            target = rng.choice(hazards)
        else:
            target = (rng.randint(2, ROWS - 1), rng.randint(2, COLS - 1))
        p = path(grid, (st["r"], st["c"]), target, avoid=greedy)
        for m in (p or "")[: length - len(moves)]:
            moves += m.lower() if rng.random() < 0.05 else m
            st = step(grid, st, m)
            if st["hp"] <= 0 or st["won"]:
                break
    if rng.random() < 0.3:
        moves += "".join(rng.choice("UDLR") for _ in range(5))  # moves after the end are ignored
    return moves[:build_workbook.MAX_MOVES]


def make_games(grid, solution, n_random):
    """10 fixed games, then n_random random walks from seed 45."""
    rng = random.Random(45)
    games = ["", "U", "DDDRRR", solution, solution + "LLL", "DDDRRRR" * 3, "dddrrr", "D D X R", DEATH, DEATH + "UUUR"]
    return games + [random_game(grid, rng, rng.choice([20, 60, 150, 400])) for _ in range(n_random)]
