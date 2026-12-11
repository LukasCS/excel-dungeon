Attribute VB_Name = "DungeonMacros"
' Excel Dungeon macros (excel-dungeon.xlsm only).
' The game itself stays in formulas. These macros only change two things:
'   - the Moves cell (Dungeon!C3): buttons and arrow keys add U, D, L or R, Undo and New game;
'   - the Map sheet (Map!A2:X15): Load level reads a level text file into it.
' tools/build_xlsm.py puts this module into the workbook; tests/macro_check.py runs every macro in a hidden Excel.
Option Explicit

Private Const MAX_MOVES As Long = 400
Private Const ROWS As Long = 14
Private Const COLS As Long = 24

Private keysOn As Boolean
Private lastError As String

' The last error a button macro caught ("" if none). A caught error beeps instead of opening the VBA error box.
Public Function DG_LastError() As String
    DG_LastError = lastError
End Function

Private Sub Caught(ByVal where As String)
    lastError = where & ": " & Err.Description
    Beep
End Sub

Private Function MovesCell() As Range
    Set MovesCell = ThisWorkbook.Names("Moves").RefersToRange
End Function

' True when the game has ended (escaped or no HP left); the engine ignores later moves anyway.
Public Function DG_GameOver() As Boolean
    DG_GameOver = ThisWorkbook.Worksheets("Dungeon").Evaluate("OR(CurWon,CurHP<=0)")
End Function

Public Sub DG_Move(ByVal letter As String)
    Dim cell As Range
    On Error GoTo failed
    Set cell = MovesCell()
    If DG_GameOver() Or Len(CStr(cell.Value)) >= MAX_MOVES Then
        Beep
        Exit Sub
    End If
    cell.Value = CStr(cell.Value) & letter
    Exit Sub
failed:
    Caught "DG_Move"
End Sub

Public Sub DG_Up()
    DG_Move "U"
End Sub

Public Sub DG_Down()
    DG_Move "D"
End Sub

Public Sub DG_Left()
    DG_Move "L"
End Sub

Public Sub DG_Right()
    DG_Move "R"
End Sub

Public Sub DG_Undo()
    Dim cell As Range, s As String
    On Error GoTo failed
    Set cell = MovesCell()
    s = CStr(cell.Value)
    If Len(s) > 0 Then cell.Value = Left$(s, Len(s) - 1)
    Exit Sub
failed:
    Caught "DG_Undo"
End Sub

' The Moves cell is merged (C3:Y3), so it is emptied by value: ClearContents on it raises an error.
Public Sub DG_NewGame()
    On Error GoTo failed
    MovesCell().Value = ""
    Exit Sub
failed:
    Caught "DG_NewGame"
End Sub

' Button: asks for a level file, then loads it.
Public Sub DG_LoadLevel()
    Dim path As Variant, problem As String
    On Error GoTo failed
    path = Application.GetOpenFilename("Level files (*.txt),*.txt", , "Pick a level file (14 lines of 24 characters)")
    If VarType(path) = vbBoolean Then Exit Sub
    problem = DG_LoadLevelFrom(CStr(path))
    If problem <> "" Then MsgBox problem, vbExclamation, "Level not loaded"
    Exit Sub
failed:
    Caught "DG_LoadLevel"
End Sub

' Reads a level file into Map!A2:X15 and starts a new game. Returns "" when loaded, otherwise why not
' (the map is then left as it was). Same rules as powerquery/LoadLevel.pq, plus walls all around.
Public Function DG_LoadLevelFrom(ByVal path As String) As String
    Dim text As String, raw() As String, lines() As String, n As Long, i As Long, r As Long, c As Long
    Dim ch As String, starts As Long, stairs As Long, grid() As Variant

    On Error GoTo cannotRead
    text = ReadUtf8(path)
    On Error GoTo cannotLoad
    text = Replace(Replace(text, vbCrLf, vbLf), vbCr, vbLf)
    raw = Split(text, vbLf)
    ReDim lines(0 To UBound(raw) + 1)
    For i = 0 To UBound(raw)
        If Len(Trim$(raw(i))) > 0 Then
            lines(n) = raw(i)
            n = n + 1
        End If
    Next i
    If n <> ROWS Then
        DG_LoadLevelFrom = "The level must have " & ROWS & " lines; this file has " & n & "."
        Exit Function
    End If
    ReDim grid(1 To ROWS, 1 To COLS)
    For r = 1 To ROWS
        If Len(lines(r - 1)) <> COLS Then
            DG_LoadLevelFrom = "Every line of the level must be " & COLS & " characters long (line " & r & " has " & Len(lines(r - 1)) & ")."
            Exit Function
        End If
        For c = 1 To COLS
            ch = Mid$(lines(r - 1), c, 1)
            If ch = "@" Then starts = starts + 1
            If ch = ">" Then stairs = stairs + 1
            If (r = 1 Or r = ROWS Or c = 1 Or c = COLS) And ch <> "#" Then
                DG_LoadLevelFrom = "The level needs walls (#) all around; line " & r & ", column " & c & " is '" & ch & "'."
                Exit Function
            End If
            grid(r, c) = ch
        Next c
    Next r
    If starts <> 1 Then
        DG_LoadLevelFrom = "The level needs exactly one start square (@)."
        Exit Function
    End If
    If stairs <> 1 Then
        DG_LoadLevelFrom = "The level needs exactly one stairs square (>)."
        Exit Function
    End If
    With ThisWorkbook.Worksheets("Map")
        .Range("A2").Resize(ROWS, COLS).NumberFormat = "@"
        .Range("A2").Resize(ROWS, COLS).Value = grid
    End With
    ThisWorkbook.Names("LevelPath").RefersToRange.Value = path
    DG_NewGame
    DG_LoadLevelFrom = ""
    Exit Function
cannotRead:
    DG_LoadLevelFrom = "Cannot read the file: " & Err.Description
    Exit Function
cannotLoad:
    DG_LoadLevelFrom = "Cannot load the level: " & Err.Description
End Function

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' text
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile path
    ReadUtf8 = stream.ReadText
    stream.Close
End Function

' Arrow keys move you while the Dungeon sheet of this workbook is the active sheet.
' ThisWorkbook switches them on and off as sheets and workbooks change, so other sheets keep normal arrow keys.
Public Sub DG_KeysOn()
    Application.OnKey "{UP}", "DG_Up"
    Application.OnKey "{DOWN}", "DG_Down"
    Application.OnKey "{LEFT}", "DG_Left"
    Application.OnKey "{RIGHT}", "DG_Right"
    Application.OnKey "^z", "DG_Undo"
    keysOn = True
End Sub

Public Sub DG_KeysOff()
    Application.OnKey "{UP}"
    Application.OnKey "{DOWN}"
    Application.OnKey "{LEFT}"
    Application.OnKey "{RIGHT}"
    Application.OnKey "^z"
    keysOn = False
End Sub

Public Function DG_KeysAreOn() As Boolean
    DG_KeysAreOn = keysOn
End Function

Public Sub DG_SyncKeys()
    On Error GoTo failed
    If ActiveWorkbook Is ThisWorkbook And ActiveSheet.Name = "Dungeon" Then DG_KeysOn Else DG_KeysOff
    Exit Sub
failed:
    Caught "DG_SyncKeys"
End Sub
