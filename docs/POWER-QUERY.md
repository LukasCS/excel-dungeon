# Loading a level with Power Query

The game reads its level from the `Map` sheet, cells `A2:X15` (the name `MapTiles`).
You can type a level there by hand, or load one from a text file with the query in
`powerquery/LoadLevel.pq`.

`tests/powerquery_check.py` runs this query in real Excel (Microsoft 365, version 16.0, on
2026-12-11) through Excel's object model: 5 of 5 checks. It loads a level file, the pasted
level plays correctly in both engines, and a broken file is refused with the query's own
message. The menu clicks below follow the same steps; they were not clicked through by hand.

## Steps (Excel for Windows, Microsoft 365)

1. Copy the `levels` folder somewhere on your computer.
2. In the workbook, open the `Map` sheet and type the full path of the level file
   into cell `A22` (named `LevelPath`), for example `C:\ExcelDungeon\levels\level1.txt`.
3. Data > Get Data > From Other Sources > Blank Query.
4. In the Power Query editor: Home > Advanced Editor. Paste the whole of
   `LoadLevel.pq` and press Done. Name the query `LoadLevel`.
5. Home > Close & Load To... > Table > **New worksheet**. The level appears there as a
   table with 14 rows and the columns `C1` to `C24`.
6. Select the table's 14 data rows (not the header), copy them, click `Map!A2` and use
   Paste Special > Values. The game now plays the new level.
7. To switch levels later: change `A22`, Data > Refresh All, and paste again.

Do not load the query onto the `Map` sheet itself. A query table created there inserts 24
whole columns, which moves the level and `LevelPath` to columns Y to AV; the game then keeps
playing the old level (measured in the same test).

## What the query checks

- The file has 14 non-empty lines.
- Every line is 24 characters.
- There is exactly one `@` (start square).

A file that breaks a rule stops the refresh with a message such as
`The level must have 14 lines; this file has 13.`, and the table keeps the last good level.

It does not check that the level can be won. Use `python3 dungeon/reference.py`
style checks for that (see `tests/check.py`), or play it.
