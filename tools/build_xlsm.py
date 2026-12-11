"""Builds excel-dungeon.xlsm: excel-dungeon.xlsx plus the macros in macros/ and buttons on the Dungeon sheet.

    python tools/build_xlsm.py

Needs Windows, Microsoft Excel, pywin32, and Excel's "Trust access to the VBA project object model"
(File > Options > Trust Center > Trust Center Settings > Macro Settings), because the code is put in through
Excel's VBA project. Excel runs hidden, in its own instance. Run it again after build_workbook.py changes the .xlsx.
"""
import os
import shutil
import sys
import tempfile

import pywintypes
import win32com.client

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(ROOT, "excel-dungeon.xlsx")
XLSM = os.path.join(ROOT, "excel-dungeon.xlsm")
BAS = os.path.join(ROOT, "macros", "DungeonMacros.bas")
THIS = os.path.join(ROOT, "macros", "ThisWorkbook.vba")

# (text, macro, cell whose top-left corner the button sits on, width in columns)
BUTTONS = [
    ("Up", "DG_Up", "E22", 3),
    ("Left", "DG_Left", "B23", 3),
    ("Right", "DG_Right", "H23", 3),
    ("Down", "DG_Down", "E24", 3),
    ("Undo", "DG_Undo", "M22", 4),
    ("New game", "DG_NewGame", "M24", 4),
    ("Load level...", "DG_LoadLevel", "R22", 5),
]
NOTE = ("Macro buttons (excel-dungeon.xlsm only). While this sheet is active the arrow keys also move you "
        "and Ctrl+Z takes back a move.")


def main():
    work = tempfile.mkdtemp(prefix="excel-dungeon-xlsm-")
    copy = os.path.join(work, "excel-dungeon.xlsx")
    shutil.copy(XLSX, copy)
    excel = win32com.client.DispatchEx("Excel.Application")  # its own hidden instance, never the user's window
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        book = excel.Workbooks.Open(copy)
        try:
            project = book.VBProject
            project.VBComponents.Count
        except pywintypes.com_error:
            book.Close(SaveChanges=False)
            print("Excel refuses access to the VBA project: switch on 'Trust access to the VBA project object model' "
                  "(File > Options > Trust Center > Trust Center Settings > Macro Settings) and run again.")
            return 1
        project.VBComponents.Import(BAS)
        this = project.VBComponents(book.CodeName or "ThisWorkbook")  # the ThisWorkbook object
        with open(THIS, encoding="utf-8") as f:
            this.CodeModule.AddFromString("\n".join(line for line in f.read().splitlines() if line != "Option Explicit"))

        sheet = book.Worksheets("Dungeon")
        sheet.Range("B21").Value = NOTE
        sheet.Range("B21").Font.Color = 0x555555
        for text, macro, anchor, width in BUTTONS:
            cell = sheet.Range(anchor)
            span = cell.Resize(1, width)
            shape = sheet.Shapes.AddShape(5, cell.Left, cell.Top + 2, span.Width, 20)  # rounded rectangle
            shape.Name = "Button " + text.rstrip(".")
            shape.OnAction = macro
            shape.Fill.ForeColor.RGB = 0x4A3A2E  # dark blue-grey (BGR)
            shape.Line.Visible = False
            frame = shape.TextFrame2
            frame.TextRange.Text = text
            frame.TextRange.Font.Size = 10
            frame.TextRange.Font.Bold = True
            frame.TextRange.Font.Fill.ForeColor.RGB = 0xFFFFFF
            frame.TextRange.ParagraphFormat.Alignment = 2  # centre
            frame.VerticalAnchor = 3  # middle
        sheet.Activate()
        sheet.Range("C3").Select()
        if os.path.exists(XLSM):
            os.remove(XLSM)
        book.SaveAs(XLSM, FileFormat=52)  # xlOpenXMLWorkbookMacroEnabled
        book.Close(SaveChanges=False)
    finally:
        excel.Quit()
        shutil.rmtree(work, ignore_errors=True)
    print("wrote", XLSM)
    return 0


if __name__ == "__main__":
    sys.exit(main())
