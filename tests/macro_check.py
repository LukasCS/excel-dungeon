"""Runs every macro of excel-dungeon.xlsm in real Excel (Windows, Microsoft 365) and checks what it does.

  - the .xlsm has a VBA project and the .xlsx has none,
  - every button on the Dungeon sheet calls a macro of the workbook,
  - the stored 72-move solution, played one button macro at a time, wins with score 80, and the fogged map
    matches the Python reference rules,
  - moves after the end, and past 400 moves, are not added; Undo and New game,
  - arrow keys are taken over only while the Dungeon sheet is active (the macro records it; no key is pressed),
  - Load level reads a second level that then plays correctly in both engines, and refuses six broken files
    with its own message, leaving the map as it was.

Excel runs hidden, in its own instance, on a copy of the workbook in a temporary folder; the shipped file is not
changed. Macros run because Excel enables them for workbooks opened through automation.
Needs Windows, Excel and pywin32. Exit code 1 when a check fails.
"""
import json
import os
import shutil
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

import win32com.client  # noqa: E402

from dungeon.reference import COLS, ROWS, load_map, run, view  # noqa: E402

results = []


def check(name, good, detail=""):
    results.append({"check": name, "passed": bool(good), "detail": str(detail)})
    print(("ok   " if good else "FAIL ") + name, detail, flush=True)


def has_vba(path):
    with zipfile.ZipFile(path) as z:
        return any(n.endswith("vbaProject.bin") for n in z.namelist())


def main():
    xlsm = os.path.join(ROOT, "excel-dungeon.xlsm")
    check("excel-dungeon.xlsm holds the macros, excel-dungeon.xlsx holds none",
          has_vba(xlsm) and not has_vba(os.path.join(ROOT, "excel-dungeon.xlsx")))

    level1 = load_map(os.path.join(ROOT, "levels", "level1.txt"))
    solution = open(os.path.join(ROOT, "levels", "level1.solution.txt")).read().strip()
    mirrored = [line[::-1] for line in level1]
    work = tempfile.mkdtemp(prefix="excel-dungeon-macros-")
    files = {}

    def level_file(name, lines):
        path = os.path.join(work, name + ".txt")
        with open(path, "w", encoding="utf-8", newline="\r\n") as f:
            f.write("\n".join(lines) + "\n")
        files[name] = path
        return path

    level_file("mirrored", mirrored)
    broken = {
        "13 lines": (mirrored[:13], "must have 14 lines"),
        "short line": (mirrored[:3] + [mirrored[3][:23]] + mirrored[4:], "24 characters"),
        "two starts": ([mirrored[0], mirrored[1][:5] + "@" + mirrored[1][6:]] + mirrored[2:], "exactly one start"),
        "no stairs": ([line.replace(">", ".") for line in mirrored], "exactly one stairs"),
        "hole in the wall": ([mirrored[0][:4] + "." + mirrored[0][5:]] + mirrored[1:], "walls (#) all around"),
    }
    for name, (lines, _) in broken.items():
        level_file(name, lines)
    copy = os.path.join(work, "excel-dungeon.xlsm")
    shutil.copy(xlsm, copy)

    excel = win32com.client.DispatchEx("Excel.Application")  # its own hidden instance, never the user's window
    excel.Visible = False
    excel.DisplayAlerts = False
    version = "?"
    try:
        version = excel.Version
        book = excel.Workbooks.Open(copy)
        dungeon, mp, speed = book.Worksheets("Dungeon"), book.Worksheets("Map"), book.Worksheets("Speedrun")

        def macro(name, *args):
            return excel.Run(f"'{book.Name}'!{name}", *args)

        def moves():
            return str(dungeon.Range("C3").Value or "")

        def status():
            return str(dungeon.Range("AB12").Value)

        def fog():
            return ["".join(str(v) for v in r) for r in dungeon.Range(dungeon.Cells(6, 2), dungeon.Cells(5 + ROWS, 1 + COLS)).Value]

        def grid_of_map():
            return ["".join(str(v or "") for v in row) for row in mp.Range(mp.Cells(2, 1), mp.Cells(1 + ROWS, COLS)).Value]

        names = {"DG_Up", "DG_Down", "DG_Left", "DG_Right", "DG_Undo", "DG_NewGame", "DG_LoadLevel"}
        actions = {s.Name: s.OnAction.split("!")[-1] for s in dungeon.Shapes}
        check("7 buttons on the Dungeon sheet, each calling a macro of the workbook", set(actions.values()) == names,
              ", ".join(f"{k}: {v}" for k, v in sorted(actions.items())))

        mp.Activate()
        off = macro("DG_KeysAreOn")
        dungeon.Activate()
        on = macro("DG_KeysAreOn")
        speed.Activate()
        off_again = macro("DG_KeysAreOn")
        dungeon.Activate()
        check("arrow keys are taken over on the Dungeon sheet only (Map: off, Dungeon: on, Speedrun: off)",
              (off, on, off_again) == (False, True, False), (off, on, off_again))

        macro("DG_NewGame")
        button = {"U": "DG_Up", "D": "DG_Down", "L": "DG_Left", "R": "DG_Right"}
        for letter in solution:
            macro(button[letter.upper()])
        fin = run(level1, solution)
        check("the 72-move solution, one button macro per move, escapes with score 80 and the map matches the rules",
              moves() == solution.upper() and status() == "You escaped! Score: 80" and fog() == view(level1, fin),
              f"{len(moves())} moves, status '{status()}'")
        macro("DG_Right")
        check("a move after the game ended is not added", len(moves()) == len(solution), len(moves()))
        macro("DG_Undo")
        check("Undo takes back the last move (the game is open again)",
              moves() == solution.upper()[:-1] and status() == "Exploring", status())
        macro("DG_NewGame")
        check("New game empties the moves and the turn counter", moves() == "" and dungeon.Range("AB9").Value == 0,
              dungeon.Range("AB9").Value)
        dungeon.Range("C3").Value = "X" * 400
        macro("DG_Up")
        check("no move is added past 400 moves", len(moves()) == 400, len(moves()))

        problem = macro("DG_LoadLevelFrom", files["mirrored"])
        route = "RRRDDD" + "DDRRLLUU" * 3
        for letter in route:
            macro(button[letter])
        fin = run(mirrored, route)
        state = speed.Range("B7:K7").Value[0]
        check("Load level reads a second level into the Map sheet and starts a new game; it plays like the rules",
              problem == "" and grid_of_map() == mirrored and mp.Range("A22").Value == files["mirrored"]
              and fog() == view(mirrored, fin), f"'{problem}', turn {fin['turn']}, HP {fin['hp']}")
        check("and the LAMBDA engine agrees", [float(x) for x in state[:7]] ==
              [float(x) for x in (fin["r"], fin["c"], fin["hp"], fin["gold"], fin["keys"], int(fin["won"]), fin["turn"])]
              and speed.Cells(10 + ROWS + 1, 13).Value == "Yes, they agree")
        refused = []
        for name, (_, words) in broken.items():
            said = macro("DG_LoadLevelFrom", files[name])
            refused.append(words in said and grid_of_map() == mirrored)
            print(f"     {name}: {said}")
        said = macro("DG_LoadLevelFrom", os.path.join(work, "missing.txt"))
        refused.append(said.startswith("Cannot read the file") and grid_of_map() == mirrored)
        print(f"     missing file: {said}")
        check("6 bad level files are refused with a message and the map stays as it was", all(refused),
              f"{sum(refused)} of {len(refused)}")
        caught = macro("DG_LastError")
        check("no macro caught an error during the run", caught == "", caught)
        book.Close(SaveChanges=False)
    finally:
        excel.Quit()
        shutil.rmtree(work, ignore_errors=True)
    with open(os.path.join(ROOT, "results", "macros.json"), "w", encoding="utf-8") as f:
        json.dump({"excel_version": version, "checks": results}, f, indent=1)
    passed = sum(r["passed"] for r in results)
    print(f"Macros in Excel {version}: {passed} of {len(results)} checks")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
