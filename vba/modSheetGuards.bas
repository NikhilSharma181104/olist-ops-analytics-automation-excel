Attribute VB_Name = "modSheetGuards"
Option Explicit

' Central password constant (keeps UI safe from accidental edits; NOT military encryption)
Private Const SHEET_PASS As String = "OlistOps2026"

' ==============================================================================
' Safely unprotects a worksheet before VBA writes to it
' ==============================================================================
Public Sub UnprotectSheetSafe(ByVal ws As Worksheet)
    If ws.ProtectContents Then
        ws.Unprotect Password:=SHEET_PASS
    End If
End Sub

' ==============================================================================
' Re-protects a worksheet after VBA finishes writing
' allowSelectionOfLocked = False keeps users strictly inside blue input cells!
' ==============================================================================
Public Sub ProtectSheetSafe(ByVal ws As Worksheet, Optional ByVal allowLockedSelection As Boolean = True)
    ws.Protect Password:=SHEET_PASS, _
               UserInterfaceOnly:=True, _
               AllowSorting:=True, _
               AllowFiltering:=True, _
               AllowUsingPivotTables:=True
               
    If Not allowLockedSelection Then
        ws.EnableSelection = xlUnlockedCells
    Else
        ws.EnableSelection = xlNoRestrictions
    End If
End Sub

' ==============================================================================
' Appends a structured row to Audit_Log (tbl_AuditLog)
' Never uses clipboard PasteSpecial!
' ==============================================================================
Public Sub WriteAuditLog(ByVal actionType As String, ByVal refID As String, ByVal details As String)
    Dim wsLog As Worksheet
    Dim loLog As ListObject
    Dim newRow As ListRow
    Dim nextLogNum As Long

    Set wsLog = ThisWorkbook.Worksheets("Audit_Log")
    Set loLog = wsLog.ListObjects("tbl_AuditLog")

    UnprotectSheetSafe wsLog

    nextLogNum = loLog.ListRows.Count + 1
    Set newRow = loLog.ListRows.Add

    With newRow
        .Range(1, 1).Value = "LOG-" & Format$(nextLogNum, "00000")
        .Range(1, 2).Value = Now
        .Range(1, 3).Value = Environ$("USERNAME")
        .Range(1, 4).Value = actionType
        .Range(1, 5).Value = refID
        .Range(1, 6).Value = details
    End With

    ProtectSheetSafe wsLog, True
End Sub
