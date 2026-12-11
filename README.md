# Excel Dungeon

A small dungeon crawler that runs entirely on spreadsheet formulas. There is no
macro and no code inside the file. You type moves (`U`, `D`, `L`, `R`) into one
cell, and about 8,700 formulas work out where you are, what you fought, what you
picked up, and what part of the map you have seen.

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

Power Query: `powerquery/LoadLevel.pq` loads a level text file into the `Map`
sheet. Steps are in [docs/POWER-QUERY.md](docs/POWER-QUERY.md).

Macros: none. I could not build or test a VBA project here, so the file has no
macros and opens without a security prompt.

## What was tested, and how

`python3 tests/check.py` runs everything below. Numbers are from the last full run.

| Part | How it was tested | Result |
|---|---|---|
| Plain-formula engine (`Engine` and `Dungeon` sheets) | LibreOffice Calc 24.2 (headless, driven from Python) recalculates the file for each game; every `Engine` cell (400 moves x 21 columns), every map cell and the status line are compared with a separate Python version of the rules (`dungeon/reference.py`) | 410 of 410 games match |
| LAMBDA layer (`Speedrun` sheet and the `DG_*` names) | The formulas stored in the file are run by `tests/mini_excel.py`, a small evaluator written for this project that follows Excel's rules for the functions used. LibreOffice 24.2 cannot run `LAMBDA`, `LET` or `REDUCE`, and Excel was not available | 120 of 120 games match |
| Power Query (`LoadLevel.pq`) | Not run. No Power Query engine was available | untested |
| The tests themselves | `tests/mutation_check.py` changes a goblin's cost from 2 HP to 3 HP, once in each engine, and runs the quick check | both changes caught (3 of 70 and 7 of 25 games still match) |

The 410 test games: 10 fixed ones (the solution, a losing route, empty input,
lowercase letters, junk characters, moves after the game ended) and 400 random
walks that head for random squares and for monsters, traps, doors and potions.
By the reference rules, 7 of them win, 15 die and 388 stop partway.

The LAMBDA layer has not been opened in real Excel. The evaluator is a check of
the formula logic, not a proof that Excel gives the same answer. The full test
run took 83 s (LibreOffice part 65 s, LAMBDA part 15 s).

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
```

A level is 14 lines of 24 characters with walls all around, exactly one `@`
and one `>`. The legend is on the `Map` sheet.

## Files

- `build_workbook.py`: writes the workbook (xlsxwriter).
- `dungeon/reference.py`: the rules in Python, used as the answer key.
- `tests/check.py`, `tests/lo_engine.py`, `tests/mini_excel.py`, `tests/mutation_check.py`: the tests.
- `levels/`: the level and its stored solution.
- `powerquery/LoadLevel.pq`, `docs/POWER-QUERY.md`: level loading with Power Query.

## License

MIT, see `LICENSE`.
