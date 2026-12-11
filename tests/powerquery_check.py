"""Runs powerquery/LoadLevel.pq in real Excel (Windows, Microsoft 365), the way docs/POWER-QUERY.md tells a player to:

  1. a second level (level 1 mirrored left to right) is written to a text file and its path into Map!A22 (LevelPath),
  2. the query is added to the workbook and loaded as a table on a new sheet "Level", then refreshed,
  3. the table's 14 rows are pasted as values into Map!A2:X15, and the game (both engines) must then play on the new
     level like the Python reference rules,
  4. a broken level file (13 lines) must make the refresh fail with the query's own message and leave the table as it was.

Why a new sheet: a query table created on the Map sheet inserts 24 whole columns there (measured 2026-12-11), which
moves MapTiles and LevelPath to columns Y:AV, and the game keeps playing the old level.

Excel runs hidden, on a copy of the workbook in a temporary folder; the shipped file is not changed.
Needs Windows, Excel and pywin32. Exit code 1 when a check fails.
"""
import json
import os
import shutil
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

import pywintypes  # noqa: E402
import win32com.client  # noqa: E402

from dungeon.reference import COLS, ROWS, load_map, run, view  # noqa: E402

results = []


def check(name, good, detail=""):
    results.append({"check": name, "passed": bool(good), "detail": detail})
    print(("ok   " if good else "FAIL ") + name, detail, flush=True)


def grid_of(sheet):
    return ["".join(str(v or "") for v in row) for row in sheet.Range(sheet.Cells(2, 1), sheet.Cells(1 + ROWS, COLS)).Value]


def main():
    level1 = open(os.path.join(ROOT, "levels", "level1.txt"), encoding="utf-8").read().splitlines()
    mirrored = [line[::-1] for line in level1 if line]
    work = tempfile.mkdtemp(prefix="excel-dungeon-pq-")
    good_file = os.path.join(work, "mirrored.txt")
    bad_file = os.path.join(work, "broken.txt")
    with open(good_file, "w", encoding="utf-8", newline="\r\n") as f:
        f.write("\n".join(mirrored) + "\n")
    with open(bad_file, "w", encoding="utf-8") as f:
        f.write("\n".join(mirrored[:13]) + "\n")
    copy = os.path.join(work, "excel-dungeon.xlsx")
    shutil.copy(os.path.join(ROOT, "excel-dungeon.xlsx"), copy)
    query = open(os.path.join(ROOT, "powerquery", "LoadLevel.pq"), encoding="utf-8").read()
    grid = load_map(good_file)
    moves = "RRRDDD" + "DDRRLLUU" * 3

    excel = win32com.client.DispatchEx("Excel.Application")  # its own hidden instance, never the user's window
    excel.Visible = False
    excel.DisplayAlerts = False
    version = "?"
    try:
        version = excel.Version
        book = excel.Workbooks.Open(copy)
        mp, dungeon, speed = book.Worksheets("Map"), book.Worksheets("Dungeon"), book.Worksheets("Speedrun")
        mp.Range("A22").Value = good_file
        book.Queries.Add("LoadLevel", query)
        level = book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count))
        level.Name = "Level"
        table = level.ListObjects.Add(
            0, 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location="LoadLevel";Extended Properties=""',
            None, 1, level.Range("$A$1"))
        table.QueryTable.CommandType = 2  # xlCmdSql
        table.QueryTable.CommandText = "SELECT * FROM [LoadLevel]"
        table.QueryTable.BackgroundQuery = False
        try:
            table.QueryTable.Refresh(False)
            error = ""
        except pywintypes.com_error as e:
            error = str(e)
        check("the query reads the level file named in LevelPath: 14 rows of 24 cells on the Level sheet",
              not error and grid_of(level) == mirrored and table.ListRows.Count == 14, error[:200])
        check("nothing on the Map sheet moved", book.Names("MapTiles").RefersTo == "=Map!$A$2:$X$15"
              and book.Names("LevelPath").RefersTo == "=Map!$A$22", book.Names("MapTiles").RefersTo)

        table.DataBodyRange.Copy()
        mp.Range("A2").PasteSpecial(-4163)  # xlPasteValues
        excel.CutCopyMode = False
        dungeon.Range("C3").Value = moves
        excel.CalculateFull()
        fin = run(grid, moves)
        fog = ["".join(str(v) for v in r) for r in dungeon.Range(dungeon.Cells(6, 2), dungeon.Cells(5 + ROWS, 1 + COLS)).Value]
        state = speed.Range("B7:K7").Value[0]
        check("pasted into Map!A2, the game plays the new level: the fogged map matches the reference rules",
              grid_of(mp) == mirrored and fog == view(grid, fin), f"{len(moves)} moves, turn {fin['turn']}, HP {fin['hp']}")
        check("and the LAMBDA engine on the Speedrun sheet agrees", [float(x) for x in state[:7]] ==
              [float(x) for x in (fin["r"], fin["c"], fin["hp"], fin["gold"], fin["keys"], int(fin["won"]), fin["turn"])]
              and speed.Cells(10 + ROWS + 1, 13).Value == "Yes, they agree")

        mp.Range("A22").Value = bad_file
        try:
            table.QueryTable.Refresh(False)
            message = ""
        except pywintypes.com_error as e:
            message = str(e)
        check("a level with 13 lines is refused with the query's own message, and the table keeps the last level",
              "14 lines" in message and grid_of(level) == mirrored, message[-120:])
        book.Close(SaveChanges=False)
    finally:
        excel.Quit()
        shutil.rmtree(work, ignore_errors=True)
    with open(os.path.join(ROOT, "results", "powerquery.json"), "w", encoding="utf-8") as f:
        json.dump({"excel_version": version, "checks": results}, f, indent=1)
    passed = sum(r["passed"] for r in results)
    print(f"Power Query in Excel {version}: {passed} of {len(results)} checks")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
