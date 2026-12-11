"""Plays the test games in real Microsoft Excel (Windows, Excel 365) and compares both engines with the Python
reference rules:

  - the LAMBDA engine on the Speedrun sheet (DG_RUN, REDUCE, MAKEARRAY), which LibreOffice cannot run,
  - the plain-formula engine and the fogged map on the Dungeon sheet,
  - the cell on the Speedrun sheet that says whether the two engines agree.

    python tests/excel_check.py            the first 120 games of tests/check.py
    python tests/excel_check.py --all      all 410

Excel runs hidden, on a copy of the workbook in a temporary folder; the shipped file is not changed.
Needs Windows, Excel and pywin32. Exit code 1 when a game does not match.
"""
import json
import os
import shutil
import sys
import tempfile
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)
sys.path.insert(0, HERE)

import win32com.client  # noqa: E402

from dungeon.reference import COLS, ROWS, load_map, run, view  # noqa: E402
from games import make_games  # noqa: E402

grid = load_map(os.path.join(ROOT, "levels", "level1.txt"))
SOLUTION = open(os.path.join(ROOT, "levels", "level1.solution.txt")).read().strip()


def rows_of(rng):
    value = rng.Value
    return [["" if v is None else v for v in row] for row in value]


def main():
    games = make_games(grid, SOLUTION, 400)
    if "--all" not in sys.argv:
        games = games[:120]
    work = tempfile.mkdtemp(prefix="excel-dungeon-")
    copy = os.path.join(work, "excel-dungeon.xlsx")
    shutil.copy(os.path.join(ROOT, "excel-dungeon.xlsx"), copy)
    excel = win32com.client.DispatchEx("Excel.Application")  # its own hidden instance, never the user's window
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    started = time.time()
    bad = []
    try:
        version = excel.Version
        book = excel.Workbooks.Open(copy, ReadOnly=True)
        dungeon, speed = book.Worksheets("Dungeon"), book.Worksheets("Speedrun")
        for i, moves in enumerate(games):
            dungeon.Range("C3").Value = "'" + moves  # the apostrophe keeps a move string as text
            excel.CalculateFull()
            fin = run(grid, moves)
            want = [fin["r"], fin["c"], fin["hp"], fin["gold"], fin["keys"], 1 if fin["won"] else 0, fin["turn"]]
            state = rows_of(speed.Range("B7:K7"))[0]
            got = [float(x) if x != "" else None for x in state[:7]]
            lam = got == [float(x) for x in want] and state[9] == fin["msg"]
            vis = {tuple(int(x) for x in p.split(",")) for p in str(state[7]).strip("|").split("|") if p}
            clr = {tuple(int(x) for x in p.split(",")) for p in str(state[8]).strip("|").split("|") if p}
            lam = lam and vis == fin["visited"] and clr == fin["cleared"]
            full = ["".join(str(v) for v in r) for r in rows_of(speed.Range(speed.Cells(10, 2), speed.Cells(9 + ROWS, 1 + COLS)))]
            lam_map = full == view(grid, fin, fog=False)
            fog = ["".join(str(v) for v in r) for r in rows_of(dungeon.Range(dungeon.Cells(6, 2), dungeon.Cells(5 + ROWS, 1 + COLS)))]
            cell_map = fog == view(grid, fin)
            agree = speed.Cells(10 + ROWS + 1, 13).Value
            if not (lam and lam_map and cell_map and agree == "Yes, they agree"):
                bad.append({"game": i, "moves": moves[:40], "lambda_state": lam, "lambda_map": lam_map,
                            "fogged_map": cell_map, "agree_cell": agree, "got": [str(x) for x in state]})
        book.Close(SaveChanges=False)
    finally:
        excel.Quit()
        shutil.rmtree(work, ignore_errors=True)
    seconds = round(time.time() - started, 1)
    result = {"excel_version": version, "games": len(games), "matching": len(games) - len(bad), "seconds": seconds,
              "checked": ["LAMBDA state (DG_RUN)", "LAMBDA full map (MAKEARRAY)", "fogged map of the cell engine",
                          "the 'both engines agree' cell"], "mismatches": bad[:10]}
    os.makedirs(os.path.join(ROOT, "results"), exist_ok=True)
    with open(os.path.join(ROOT, "results", "excel.json"), "w", encoding="utf-8") as f:
        json.dump(result, f, indent=1)
    for b in bad[:10]:
        print("FAIL", b)
    print(f"Excel {version}: {len(games) - len(bad)} of {len(games)} games match the reference in both engines, {seconds} s")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
