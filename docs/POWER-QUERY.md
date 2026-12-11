# Loading a level with Power Query

The game reads its level from the `Map` sheet, cells `A2:X15` (the name `MapTiles`).
You can type a level there by hand, or load one from a text file with the query in
`powerquery/LoadLevel.pq`.

This query has not been run. It was written for Excel's Power Query, and no Power
Query engine was available where the workbook was built and tested. Treat it as a
starting point and expect to fix small things the first time you run it.

## Steps (Excel for Windows or Mac, Microsoft 365)

1. Copy the `levels` folder somewhere on your computer.
2. In the workbook, open the `Map` sheet and type the full path of the level file
   into cell `A22` (named `LevelPath`), for example `C:\ExcelDungeon\levels\level1.txt`.
3. Data > Get Data > From Other Sources > Blank Query.
4. In the Power Query editor: Home > Advanced Editor. Paste the whole of
   `LoadLevel.pq` and press Done. Name the query `LoadLevel`.
5. Home > Close & Load To... > Table > Existing worksheet > `=Map!$A$1`.
   The table's header row (`C1` to `C24`) lands on row 1, so the level lands on
   `A2:X15`, where the game reads it.
6. To switch levels later, change `A22` and use Data > Refresh All.

## What the query checks

- The file has 14 non-empty lines.
- Every line is 24 characters.
- There is exactly one `@` (start square).

It does not check that the level can be won. Use `python3 dungeon/reference.py`
style checks for that (see `tests/check.py`), or play it.
