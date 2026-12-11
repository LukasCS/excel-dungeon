' Code of the ThisWorkbook object in excel-dungeon.xlsm (tools/build_xlsm.py adds it).
' Arrow keys are only taken over while the Dungeon sheet of this workbook is active.
Option Explicit

Private Sub Workbook_Open()
    DG_SyncKeys
End Sub

Private Sub Workbook_Activate()
    DG_SyncKeys
End Sub

Private Sub Workbook_Deactivate()
    DG_KeysOff
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    DG_SyncKeys
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    DG_KeysOff
End Sub
