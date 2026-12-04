Attribute VB_Name = "modRefreshAndExport"
Option Explicit

' ==============================================================================
' Refreshes all Power Query connections & PivotTables synchronously,
' timestamps Order_Entry_Form, and logs elapsed duration in Audit_Log.
' ==============================================================================
Public Sub RefreshAllAnalytics()
    Dim tStart As Double
    Dim tElapsed As Double
    Dim wsForm As Worksheet
    Dim qc As WorkbookConnection

    On Error GoTo CleanFail

    tStart = Timer
    Set wsForm = ThisWorkbook.Worksheets("Order_Entry_Form")

    Application.ScreenUpdating = False
    Application.StatusBar = "Refreshing Power Query ETL & PivotTables... Please wait."

    ' Force OLEDB/Power Query connections to finish synchronously before moving on
    For Each qc In ThisWorkbook.Connections
        On Error Resume Next
        If qc.Type = xlConnectionTypeOLEDB Then
            qc.OLEDBConnection.BackgroundQuery = False
        ElseIf qc.Type = xlConnectionTypeODBC Then
            qc.ODBCConnection.BackgroundQuery = False
        End If
        On Error GoTo CleanFail
    Next qc

    ThisWorkbook.RefreshAll
    Application.CalculateUntilAsyncQueriesDone
    DoEvents

    tElapsed = Round(Timer - tStart, 2)

    ' Stamp refresh time on Order_Entry_Form
    UnprotectSheetSafe wsForm
    wsForm.Range("out_LastRefresh").Value = Format$(Now, "yyyy-mm-dd hh:mm:ss") & " (" & tElapsed & "s)"
    ProtectSheetSafe wsForm, False

    WriteAuditLog "REFRESH_ALL", "WORKBOOK", "Completed full ETL & Pivot refresh in " & tElapsed & " seconds."
    MsgBox "All data queries and PivotTables refreshed in " & tElapsed & " seconds!", vbInformation, "Refresh Complete"

CleanExit:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    WriteAuditLog "REFRESH_ERROR", "WORKBOOK", "Err " & Err.Number & ": " & Err.Description
    MsgBox "Refresh failed (" & Err.Number & "): " & Err.Description, vbCritical, "Refresh Error"
    Resume CleanExit
End Sub

' ==============================================================================
' Exports executive & analytics sheets cleanly into outcomes\Olist_Executive_Pack_*.pdf
' Target sheets are validated dynamically; any missing sheet is skipped safely.
' ==============================================================================
Public Sub ExportDashboardPDF()
    Dim outFolder As String
    Dim pdfPath As String
    Dim targetSheets As Variant
    Dim validSheets() As String
    Dim i As Long, countValid As Long
    Dim ws As Worksheet

    On Error GoTo CleanFail

    outFolder = ThisWorkbook.Path & "\outcomes"
    If Dir(outFolder, vbDirectory) = "" Then
        MkDir outFolder
    End If

    pdfPath = outFolder & "\Olist_Executive_Pack_" & Format$(Now, "yyyymmdd_hhnn") & ".pdf"

    ' Target report sheets (Dashboard pages, Statistical Analysis, and Ops Entry Form)
    targetSheets = Array("Exec_Overview", "SLA_Control_Tower", "Unit_Economics_Pareto", "Analysis_Stats", "Order_Entry_Form")

    countValid = 0
    For i = LBound(targetSheets) To UBound(targetSheets)
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(targetSheets(i)))
        On Error GoTo CleanFail
        If Not ws Is Nothing Then
            ReDim Preserve validSheets(0 To countValid)
            validSheets(countValid) = ws.Name

            ' Configure clean landscape 1-page-wide print layout & explicit full-canvas PrintArea
            UnprotectSheetSafe ws
            Select Case ws.Name
                Case "Exec_Overview", "SLA_Control_Tower", "Unit_Economics_Pareto"
                    ws.PageSetup.PrintArea = "$B$2:$T$40"
                Case "Analysis_Stats"
                    ws.PageSetup.PrintArea = "$B$2:$O$123"
                Case "Order_Entry_Form"
                    ws.PageSetup.PrintArea = "$B$2:$G$20"
            End Select
            With ws.PageSetup
                .Orientation = xlLandscape
                .Zoom = False
                .FitToPagesWide = 1
                .FitToPagesTall = 1
            End With
            ProtectSheetSafe ws, (ws.Name <> "Order_Entry_Form")

            countValid = countValid + 1
            Set ws = Nothing
        End If
    Next i

    If countValid = 0 Then
        MsgBox "No exportable report sheets found.", vbExclamation, "Export Skipped"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    ThisWorkbook.Worksheets(validSheets).Select
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, _
                                    Filename:=pdfPath, _
                                    Quality:=xlQualityStandard, _
                                    IncludeDocProperties:=True, _
                                    IgnorePrintAreas:=False, _
                                    OpenAfterPublish:=False

    ThisWorkbook.Worksheets("Order_Entry_Form").Select

    WriteAuditLog "EXPORT_PDF", "PDF_PACK", "Exported " & countValid & " sheets to " & pdfPath
    MsgBox "Executive PDF Pack exported successfully to:" & vbCrLf & pdfPath, vbInformation, "PDF Export Complete"

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    WriteAuditLog "EXPORT_ERROR", "PDF_PACK", "Err " & Err.Number & ": " & Err.Description
    MsgBox "PDF export failed (" & Err.Number & "): " & Err.Description, vbCritical, "Export Error"
    Resume CleanExit
End Sub

