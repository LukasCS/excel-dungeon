# Excel Dungeon

A small dungeon crawler that runs entirely on spreadsheet formulas. There is no
macro and no code inside the file. You type moves (`U`, `D`, `L`, `R`) into one
cell, and about 8,700 formulas work out where you are, what you fought, what you
picked up, and what part of the map you have seen.

**See it: https://lukascs.github.io/excel-dungeon/** (plays in your browser: the page loads this repository's
`excel-dungeon.xlsx` and recalculates its formulas with HyperFormula 3.5.0. Two formulas are adapted there, and the
page says which and why; the `Speedrun` LAMBDA sheet and the macros need Excel. 50 games on the page match
`dungeon/reference.py`, checked by `tools/check_pages.py` before every publish.)

![The browser page after the stored solution: You escaped! Score: 80](docs/play.png)

![The Dungeon sheet after 40 moves](docs/screenshot.png)

*Rendered by LibreOffice from the workbook after the first 40 moves of the stored solution.*

## Play

1. Open `excel-dungeon.xlsx` (Excel 2010 or later, or LibreOffice Calc).
2. On the `Dungeon` sheet, type moves in the yellow cell, for example `DDDRRR`.
3. Add letters to keep going. Delete the cell's text to start over.

Rules: walk into a goblin (`g`, costs 2 HP) or an orc (`o`, costs 4 HP) to fight
it. Walk into a door (`D`) with a key (`k`) to unlock it. Gold (`$`) is +10,
potions (`+`) give 4 HP up to 12, traps (`^`) take 3 HP. Reach the stairs (`>`)
to win. Score is gold + 5 x HP. You only see 2 squares around every square you
have stood on.

`levels/level1.solution.txt` holds one winning route (72 moves, score 80) if you
want to check the game can be won.

## What is in the workbook

| Sheet | What it does | Needs |
|---|---|---|
| `Dungeon` | The game: moves cell, fogged map (conditional formatting), HP, gold, keys, last event | Excel 2010+ or LibreOffice |
| `Engine` | One row of plain formulas per move, 400 rows: target square, what is there, fight/unlock/move, new HP, gold, keys, position | Excel 2010+ or LibreOffice |
| `Speedrun` | The same game as one formula: `DG_RUN` folds the moves with `REDUCE` over named `LAMBDA` functions, and `MAKEARRAY` draws the whole map | Excel 365 |
| `Map` | The level, one character per cell, named `MapTiles`. Edit it, or load a level file with Power Query | any |

Named LAMBDA functions (Formulas > Name Manager):

- `DG_START`: the start state, a 1x10 array (row, column, HP, gold, keys, won, turn, visited squares, cleared squares, message).
- `DG_NOW(state, row, col)`: what is on a square now (picked-up items and beaten monsters become floor).
- `DG_STEP(state, move)`: one move.
- `DG_RUN(moves)`: `REDUCE(DG_START, MID(moves, SEQUENCE(LEN(moves)), 1), LAMBDA(acc, mv, DG_STEP(acc, mv)))`.
- `DG_CELL(state, row, col)`: one map square for `MAKEARRAY`.

The `Speedrun` sheet also has a cell that compares the LAMBDA result with the
`Engine` sheet and says whether the two engines agree.

Power Query: `powerquery/LoadLevel.pq` loads a level text file as a table, whose rows
are pasted into the `Map` sheet. Steps are in [docs/POWER-QUERY.md](docs/POWER-QUERY.md).

Macros: only in `excel-dungeon.xlsm`. `excel-dungeon.xlsx` has no VBA project and opens without a
security prompt; it is the whole game. The `.xlsm` is the same workbook plus `macros/DungeonMacros.bas`:

- buttons under the map: Up, Down, Left, Right, Undo, New game, and Load level (reads a level text file
  into the `Map` sheet, with the same rules as the Power Query plus walls all around, and says why a
  file is refused);
- arrow keys move you and Ctrl+Z takes back a move, but only while the `Dungeon` sheet is the active
  sheet; on other sheets and in other workbooks the keys work as usual.

The macros only write the moves cell and the `Map` sheet; the game is still the formulas. Excel asks
before it runs macros from a downloaded file.

## What was tested, and how

`python tools/see_it_run.py` runs everything below: `tests/check.py` and `tests/mutation_check.py` in the
`ubuntu:24.04` Docker image with LibreOffice, then, on Windows with Excel, `tests/excel_check.py --all` and
`tests/powerquery_check.py` and `tests/macro_check.py` in a hidden Excel. Numbers are from the run on 2026-12-11
on a Windows laptop.

The arrow keys were checked through the macro that records whether they are taken over, not by pressing
keys, because the test Excel has no window.

The first macro version stopped on its first button: the moves cell is merged (C3:Y3), and `ClearContents`
on part of a merged range is an error, which in a hidden Excel waits for a click on an error box nobody
can see. New game now empties the cell by value. Every button macro now catches its errors and beeps instead
of opening that box. The test reads the last caught error at the end.

| Part | How it was tested | Result |
|---|---|---|
| Plain-formula engine (`Engine` and `Dungeon` sheets) | LibreOffice Calc 24.2 (headless, driven from Python) recalculates the file for each game; every `Engine` cell (400 moves x 21 columns), every map cell and the status line are compared with a separate Python version of the rules (`dungeon/reference.py`) | 410 of 410 games match |
| Both engines in real Excel | `tests/excel_check.py` plays the same 410 games in Microsoft 365 Excel (16.0): the LAMBDA state and full map on the `Speedrun` sheet, the fogged map of the cell engine, and the "both engines agree" cell | 410 of 410 games match |
| LAMBDA layer, without Excel | The formulas stored in the file are run by `tests/mini_excel.py`, a small evaluator written for this project (LibreOffice 24.2 cannot run `LAMBDA`, `LET` or `REDUCE`) | 120 of 120 games match |
| Power Query (`LoadLevel.pq`) | `tests/powerquery_check.py` adds the query in real Excel, loads a second level, pastes it into the `Map` sheet and plays it in both engines; a broken level file must be refused | 5 of 5 checks |
| Macros (`excel-dungeon.xlsm`) | `tests/macro_check.py` runs each macro in real Excel: the 72-move solution one button macro per move (wins, score 80, map matches the rules), moves after the end and past 400 refused, Undo, New game, arrow keys taken over on the `Dungeon` sheet only, a second level loaded and played in both engines, 6 bad level files refused | 12 of 12 checks |
| The tests themselves | `tests/mutation_check.py` changes a goblin's cost from 2 HP to 3 HP, once in each engine, and runs the quick check | both changes caught (3 of 70 and 7 of 25 games still match) |

The first version of the LAMBDA layer passed the evaluator and failed in real Excel: 64 of 120 games
matched. Its state was built with `CHOOSE({1,...,10}, ...)`, and Excel answers `#VALUE!` when such a
`CHOOSE` holds text longer than 255 characters; the list of visited squares passes that length after
about 40 moves. The state is now built with `HSTACK`, and the evaluator now copies that Excel limit, so
it would catch the old version too.

The 410 test games: 10 fixed ones (the solution, a losing route, empty input,
lowercase letters, junk characters, moves after the game ended) and 400 random
walks that head for random squares and for monsters, traps, doors and potions.
By the reference rules, 7 of them win, 15 die and 388 stop partway.

The LibreOffice part took 30.5 s, the evaluator 6.8 s, and the 410 games in real
Excel 20.0 s in one run and 32.0 s in a later one the same day.

The file stores each formula's result for the shown moves, so viewers that do
not calculate (file previews, some phone apps) still show the start of the game.
Excel and LibreOffice recalculate on their own.

## Build it yourself

```
python3 -m pip install xlsxwriter openpyxl
python3 build_workbook.py                       # writes excel-dungeon.xlsx from levels/level1.txt
python3 build_workbook.py my_level.txt out.xlsx --moves DDDRRR
python3 tests/check.py                          # needs LibreOffice and its Python bridge (python3-uno)
python3 tests/check.py --quick                  # 70 games instead of 410
python tools/build_xlsm.py                      # Windows + Excel: writes excel-dungeon.xlsm from the .xlsx and macros/
python tests/macro_check.py                     # Windows + Excel: runs every macro
```

`tools/build_xlsm.py` puts the code in through Excel's VBA project, so it needs "Trust access to the VBA
project object model" (File > Options > Trust Center > Trust Center Settings > Macro Settings). Switch it
off again afterwards: while it is on, any program on the PC can read and change macros in your workbooks.
Playing the `.xlsm` does not need it.

A level is 14 lines of 24 characters with walls all around, exactly one `@`
and one `>`. The legend is on the `Map` sheet.

## Files

- `build_workbook.py`: writes the workbook (xlsxwriter).
- `macros/DungeonMacros.bas`, `macros/ThisWorkbook.vba`, `tools/build_xlsm.py`: the macros and the script that builds `excel-dungeon.xlsm`.
- `dungeon/reference.py`: the rules in Python, used as the answer key.
- `tests/check.py`, `tests/lo_engine.py`, `tests/mini_excel.py`, `tests/mutation_check.py`: the tests.
- `levels/`: the level and its stored solution.
- `powerquery/LoadLevel.pq`, `docs/POWER-QUERY.md`: level loading with Power Query.

## License

MIT, see `LICENSE`.
