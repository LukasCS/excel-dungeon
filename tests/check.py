"""Checks for Excel Dungeon. Run from the repo folder:

    python3 tests/check.py            # full run
    python3 tests/check.py --quick    # fewer random games

What is tested, and by what:
  1. The level and the Python reference rules (the solution wins).
  2. The .xlsx structure, read back with openpyxl.
  3. The plain-formula engine and the fogged map, recalculated by LibreOffice
     and compared cell by cell with the Python reference over many games.
  4. The LAMBDA formulas stored in the file, run by tests/mini_excel.py
     (LibreOffice cannot run LAMBDA; Excel is not available here).
"""

import os
import random
import sys
import time
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)
sys.path.insert(0, HERE)

import openpyxl  # noqa: E402

import build_workbook  # noqa: E402
from dungeon.reference import (COLS, DIRS, ROWS, engine_rows, load_map, new_state, path,  # noqa: E402
                               run, step, view)
from mini_excel import Evaluator  # noqa: E402

QUICK = "--quick" in sys.argv
passed = failed = 0
stats = {}


def check(ok, what):
    global passed, failed
    if ok:
        passed += 1
    else:
        failed += 1
        print("FAIL:", what)


def note(key, value):
    stats[key] = value
    print(f"  {key}: {value}")


MAP = os.path.join(ROOT, "levels", "level1.txt")
SOLUTION = open(os.path.join(ROOT, "levels", "level1.solution.txt")).read().strip()
OUT = os.path.join(ROOT, "excel-dungeon.xlsx")  # the file that ships is the file that is tested
grid = load_map(MAP)

# ------------------------------------------------------------------ 1
print("1. Level and reference rules")
flat = "".join(grid)
check(flat.count("@") == 1 and flat.count(">") == 1, "one start and one exit")
check(all(grid[0][c] == "#" and grid[-1][c] == "#" for c in range(COLS)), "top and bottom rows are walls")
check(all(row[0] == "#" and row[-1] == "#" for row in grid), "side columns are walls")
end = run(grid, SOLUTION)
check(end["won"], "the stored solution wins")
note("solution length", len(SOLUTION))
note("solution end", f"HP {end['hp']}, gold {end['gold']}, score {end['gold'] + 5 * end['hp']}")
check(path(grid, (2, 2), (13, 23)) is None, "the exit cannot be reached without fighting or unlocking")
check(not run(grid, SOLUTION[:-1])["won"], "one move short of the solution does not win")
check(run(grid, "DDDRRRRRUUURRRRDDDDRRRDDLLLLLUUDDRRRRRDDDRRURRDDDLLLLLLUUULLLDDLDLLL")["hp"] <= 0,
      "the stored losing route dies")


HAZARDS = [(r + 1, c + 1) for r in range(ROWS) for c in range(COLS) if grid[r][c] in "go^Dk+"]


def random_game(rng, length):
    """A walk that heads for random squares, so it fights, unlocks, dies and wins."""
    st, moves = new_state(grid), ""
    greedy = "#+" if rng.random() < 0.5 else "#"  # half the walks never drink potions
    while len(moves) < length and st["hp"] > 0 and not st["won"]:
        if rng.random() < 0.15:
            m = rng.choice("UDLRx ")
            moves += m
            st = step(grid, st, m)
            continue
        if rng.random() < 0.5:
            target = rng.choice(HAZARDS)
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


rng = random.Random(45)
n_lo = 60 if QUICK else 400
DEATH = "DDDRRRRRUUURRRRDDDDRRRDDLLLLLUUDDRRRRRDDDRRURRDDDLLLLLLUUULLLDDLDLLL"
games = ["", "U", "DDDRRR", SOLUTION, SOLUTION + "LLL", "DDDRRRR" * 3, "dddrrr", "D D X R", DEATH, DEATH + "UUUR"]
games += [random_game(rng, rng.choice([20, 60, 150, 400])) for _ in range(n_lo)]
endings = {"won": 0, "died": 0, "neither": 0}
for g in games:
    e = run(grid, g)
    endings["won" if e["won"] else "died" if e["hp"] <= 0 else "neither"] += 1
note("games for the formula tests", len(games))
note("how they end (reference)", endings)

# ------------------------------------------------------------------ 2
print("2. Workbook structure")
os.makedirs(os.path.dirname(OUT), exist_ok=True)
build_workbook.build(MAP, OUT, "")
wb = openpyxl.load_workbook(OUT)
check(wb.sheetnames == ["Dungeon", "Speedrun", "Engine", "Map"], f"sheets {wb.sheetnames}")
names = {n: wb.defined_names[n].attr_text for n in wb.defined_names}
for n in ["Moves", "MapTiles", "LevelPath", "PosR", "PosC", "CurHP", "DG_NOW", "DG_START", "DG_STEP", "DG_RUN", "DG_CELL"]:
    check(n in names, f"defined name {n}")
for n in ["DG_NOW", "DG_STEP", "DG_RUN", "DG_CELL"]:
    check(names[n].startswith("_xlfn.LAMBDA(_xlpm."), f"{n} is stored as a LAMBDA")
check("_xlfn.REDUCE(" in names["DG_RUN"] and "_xlfn.SEQUENCE(" in names["DG_RUN"], "DG_RUN uses REDUCE over SEQUENCE")
eng = wb["Engine"]
n_formulas = sum(1 for row in eng.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))
note("formulas on the Engine sheet", n_formulas)
play = wb["Dungeon"]
check(len(play.data_validations.dataValidation) >= 1, "the moves cell has data validation")
check(sum(len(cf.rules) for cf in play.conditional_formatting) >= 11, "the map has conditional formatting")
with zipfile.ZipFile(OUT) as z:
    check(not any("vbaProject" in f for f in z.namelist()), "no macros in the file")
cached = openpyxl.load_workbook(OUT, data_only=True)
shown = ["".join((cached["Dungeon"].cell(6 + r, 2 + c).value or "") for c in range(COLS)) for r in range(ROWS)]
check(shown == view(grid, new_state(grid)), "stored map results match the start of the game")
check(cached["Engine"]["M402"].value == 10, "stored HP result is 10 at the start")
note("file size (bytes)", os.path.getsize(OUT))

# ------------------------------------------------------------------ 3
print("3. Plain-formula engine in LibreOffice")
from lo_engine import LibreWorkbook  # noqa: E402

t0 = time.time()
lo = LibreWorkbook(OUT)
try:
    letters = [chr(c) for c in range(ord("B"), ord("W") + 1)]
    bad_games = 0
    for g in games:
        lo.set_moves(g)
        want = engine_rows(grid, g, build_workbook.MAX_MOVES)
        data = lo.sheets.getByName("Engine").getCellRangeByName("B2:W402").getDataArray()
        ok = True
        for i, row in enumerate(data):
            for j, letter in enumerate(letters):
                if letter not in want[i] or letter == "T":
                    continue
                w, got = want[i][letter], row[j]
                if isinstance(w, bool):
                    w = 1.0 if w else 0.0
                if isinstance(w, int):
                    w = float(w)
                if got != w:
                    if ok:
                        print(f"  game {g!r}: Engine {letter}{i + 2} is {got!r}, reference {w!r}")
                    ok = False
        fin = run(grid, g)
        disp = lo.sheets.getByName("Dungeon").getCellRangeByName("B6:Y19").getDataArray()
        if ["".join(r) for r in disp] != view(grid, fin):
            print(f"  game {g!r}: fogged map differs")
            ok = False
        status = lo.text("Dungeon", "AB12")
        want_status = (f"You escaped! Score: {fin['gold'] + 5 * fin['hp']}" if fin["won"]
                       else "You died. Delete the moves to try again." if fin["hp"] <= 0 else "Exploring")
        if status != want_status:
            print(f"  game {g!r}: status {status!r}, want {want_status!r}")
            ok = False
        bad_games += 0 if ok else 1
        check(ok, f"LibreOffice matches the reference for {g[:30]!r}")
    note("LibreOffice games matching the reference", f"{len(games) - bad_games} of {len(games)}")
    note("cells compared per game", f"{401 * 21} engine cells + {ROWS * COLS} map cells + status")
    note("LibreOffice part took (s)", round(time.time() - t0, 1))
    check(lo.error("Speedrun", "B7") != 0, "LibreOffice cannot run the LAMBDA sheet (expected)")
finally:
    lo.close()

# ------------------------------------------------------------------ 4
print("4. LAMBDA formulas run by the mini evaluator")
t0 = time.time()
ws = wb["Speedrun"]
f_run = getattr(ws["B7"].value, "text", ws["B7"].value)
f_map = getattr(ws["B10"].value, "text", ws["B10"].value)
f_agree = ws.cell(10 + ROWS + 1, 13).value
check(isinstance(f_run, str) and "DG_RUN" in f_run, "Speedrun B7 calls DG_RUN")
check(isinstance(f_map, str) and "_xlfn.MAKEARRAY(" in f_map, "Speedrun map uses MAKEARRAY")
sheets = {"Map": {(r + 2, c + 1): grid[r][c] for r in range(ROWS) for c in range(COLS)},
          "Dungeon": {}, "Engine": {}, "Speedrun": {}}
ev = Evaluator(sheets, names)
n_lambda = 25 if QUICK else 120
lambda_games = games[:n_lambda]
bad = 0
for g in lambda_games:
    sheets["Dungeon"][(3, 3)] = g
    sheets["Speedrun"][(3, 3)] = g
    fin = run(grid, g)
    rows = engine_rows(grid, g, build_workbook.MAX_MOVES)
    for letter, v in rows[-1].items():
        sheets["Engine"][(402, ord(letter) - 64)] = v
    state = ev.evaluate(f_run, "Speedrun").rows[0]
    want = [fin["r"], fin["c"], fin["hp"], fin["gold"], fin["keys"], 1 if fin["won"] else 0, fin["turn"]]
    ok = [float(x) for x in state[:7]] == [float(x) for x in want] and state[9] == fin["msg"]
    vis = {tuple(int(x) for x in p.split(",")) for p in state[7].strip("|").split("|") if p}
    clr = {tuple(int(x) for x in p.split(",")) for p in state[8].strip("|").split("|") if p}
    ok = ok and vis == fin["visited"] and clr == fin["cleared"]
    if len(lambda_games) <= 25 or lambda_games.index(g) % 4 == 0:
        m = ev.evaluate(f_map, "Speedrun")
        ok = ok and ["".join(r) for r in m.rows] == view(grid, fin, fog=False)
    ok = ok and ev.evaluate(f_agree, "Speedrun") == "Yes, they agree"
    if not ok:
        print(f"  LAMBDA game {g[:40]!r}: got {state}")
    bad += 0 if ok else 1
    check(ok, f"LAMBDA result matches the reference for {g[:30]!r}")
note("LAMBDA games matching the reference", f"{len(lambda_games) - bad} of {len(lambda_games)}")
note("LAMBDA part took (s)", round(time.time() - t0, 1))

print(f"\n{passed} passed, {failed} failed")
sys.exit(1 if failed else 0)
