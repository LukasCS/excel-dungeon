// LoadLevel: reads a level text file into the Map sheet of Excel Dungeon.
// The file path comes from the named cell LevelPath (Map!A22).
// A level is 14 lines of 24 characters; see levels/level1.txt and the legend on the Map sheet.
// This query was written for Excel's Power Query and has NOT been run:
// no Power Query engine is available where the workbook was built and tested.
let
    PathCell = Excel.CurrentWorkbook(){[Name = "LevelPath"]}[Content],
    FilePath = Text.Trim(Text.From(PathCell{0}[Column1])),
    Raw = Lines.FromBinary(File.Contents(FilePath), null, null, 65001),
    Lines = List.Select(List.Transform(Raw, each Text.TrimEnd(_, {" ", "#(cr)"})), each Text.Length(_) > 0),
    Starts = List.Count(List.Select(Lines, each Text.Contains(_, "@"))),
    Checked =
        if List.Count(Lines) <> 14 then
            error "The level must have 14 lines; this file has " & Text.From(List.Count(Lines)) & "."
        else if List.AnyTrue(List.Transform(Lines, each Text.Length(_) <> 24)) then
            error "Every line of the level must be 24 characters long."
        else if Starts <> 1 then
            error "The level needs exactly one start square (@)."
        else
            Lines,
    Cells = List.Transform(Checked, each Text.ToList(_)),
    Headers = List.Transform({1..24}, each "C" & Text.From(_)),
    Level = Table.FromRows(Cells, Headers),
    Typed = Table.TransformColumnTypes(Level, List.Transform(Headers, each {_, type text}))
in
    Typed
