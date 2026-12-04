Attribute VB_Name = "modOrderEntry"
Option Explicit

' ==============================================================================
' Main macro triggered by the "Submit Order Entry" button on Order_Entry_Form
' ==============================================================================
Public Sub SubmitManualOrder()
    Dim wsForm As Worksheet
    Dim wsData As Worksheet
    Dim loOrders As ListObject
    Dim newRow As ListRow

    ' Input variables
    Dim sOrderID As String
    Dim sEntryType As String
    Dim sStatus As String
    Dim vPurchaseDt As Variant
    Dim vEstimatedDt As Variant
    Dim vDeliveredDt As Variant
    Dim sCustState As String
    Dim sSellerState As String
    Dim sCategory As String
    Dim sPayType As String
    Dim vPrice As Variant
    Dim vFreight As Variant
    Dim vReview As Variant
    Dim sNotes As String

    ' Calculated variables
    Dim sRecordID As String
    Dim vBreachDays As Variant
    Dim dFreightRatio As Double
    Dim matchCheck As Variant
    Dim errMsg As String

    On Error GoTo CleanFail

    Set wsForm = ThisWorkbook.Worksheets("Order_Entry_Form")
    Set wsData = ThisWorkbook.Worksheets("Manual_Order_Adjustments")
    Set loOrders = wsData.ListObjects("tbl_ManualOrders")

    ' --------------------------------------------------------------------------
    ' 1. Read all Named Ranges into clean VBA variables
    ' --------------------------------------------------------------------------
    sOrderID = Trim$(CStr(wsForm.Range("inp_OrderID").Value))
    sEntryType = Trim$(CStr(wsForm.Range("inp_EntryType").Value))
    sStatus = Trim$(CStr(wsForm.Range("inp_OrderStatus").Value))
    vPurchaseDt = wsForm.Range("inp_PurchaseDate").Value
    vEstimatedDt = wsForm.Range("inp_EstimatedDate").Value
    vDeliveredDt = wsForm.Range("inp_DeliveredDate").Value
    sCustState = UCase$(Trim$(CStr(wsForm.Range("inp_CustState").Value)))
    sSellerState = UCase$(Trim$(CStr(wsForm.Range("inp_SellerState").Value)))
    sCategory = Trim$(CStr(wsForm.Range("inp_Category").Value))
    sPayType = Trim$(CStr(wsForm.Range("inp_PaymentType").Value))
    vPrice = wsForm.Range("inp_Price").Value
    vFreight = wsForm.Range("inp_Freight").Value
    vReview = wsForm.Range("inp_ReviewScore").Value
    sNotes = Trim$(CStr(wsForm.Range("inp_Notes").Value))

    ' --------------------------------------------------------------------------
    ' 2. Pre-Submit Validation Gate (Catch bad inputs BEFORE writing!)
    ' --------------------------------------------------------------------------
    errMsg = ""
    If sEntryType = "" Then errMsg = errMsg & vbCrLf & "- Entry Type is required."
    If sStatus = "" Then errMsg = errMsg & vbCrLf & "- Order Status is required."
    If Not IsDate(vPurchaseDt) Then errMsg = errMsg & vbCrLf & "- Valid Purchase Date is required."
    If Not IsDate(vEstimatedDt) Then errMsg = errMsg & vbCrLf & "- Valid Estimated Delivery Date is required."
    If Len(sCustState) <> 2 Then errMsg = errMsg & vbCrLf & "- 2-letter Customer State is required."
    If Len(sSellerState) <> 2 Then errMsg = errMsg & vbCrLf & "- 2-letter Seller State is required."
    If sCategory = "" Then errMsg = errMsg & vbCrLf & "- Product Category is required."
    If sPayType = "" Then errMsg = errMsg & vbCrLf & "- Payment Type is required."
    If Not IsNumeric(vPrice) Or Val(vPrice) <= 0 Then errMsg = errMsg & vbCrLf & "- Item Price must be > 0."
    If Not IsNumeric(vFreight) Or Val(vFreight) < 0 Then errMsg = errMsg & vbCrLf & "- Freight Value must be >= 0."

    ' Date consistency rules
    If IsDate(vPurchaseDt) And IsDate(vEstimatedDt) Then
        If CDate(vEstimatedDt) < CDate(vPurchaseDt) Then
            errMsg = errMsg & vbCrLf & "- Estimated Date cannot be earlier than Purchase Date."
        End If
    End If

    If LCase$(sStatus) = "delivered" Then
        If Not IsDate(vDeliveredDt) Then
            errMsg = errMsg & vbCrLf & "- Delivered Date is required when Order Status is 'delivered'."
        ElseIf IsDate(vPurchaseDt) And CDate(vDeliveredDt) < CDate(vPurchaseDt) Then
            errMsg = errMsg & vbCrLf & "- Delivered Date cannot be earlier than Purchase Date."
        End If
    ElseIf Not IsEmpty(vDeliveredDt) And Trim$(CStr(vDeliveredDt)) <> "" Then
        If Not IsDate(vDeliveredDt) Then
            errMsg = errMsg & vbCrLf & "- Delivered Date must be a valid date or left blank."
        End If
    End If

    ' Optional review score check (nested If prevents Type Mismatch because VBA 'Or' does not short-circuit!)
    If Not IsEmpty(vReview) And Trim$(CStr(vReview)) <> "" Then
        If Not IsNumeric(vReview) Then
            errMsg = errMsg & vbCrLf & "- Review Score must be a whole number between 1 and 5 (or blank)."
        ElseIf CLng(vReview) < 1 Or CLng(vReview) > 5 Then
            errMsg = errMsg & vbCrLf & "- Review Score must be between 1 and 5 (or blank)."
        End If
    End If

    ' Stop cleanly if any validation failed
    If errMsg <> "" Then
        MsgBox "Please fix the following before submitting:" & vbCrLf & errMsg, vbExclamation, "Validation Failed"
        Exit Sub
    End If

    ' --------------------------------------------------------------------------
    ' 3. Auto-generate Order_ID if blank, or block duplicate Order_ID for New Order
    ' --------------------------------------------------------------------------
    If sOrderID = "" Then
        sOrderID = "MAN-" & Format$(Now, "yyyymmdd-hhnnss")
    ElseIf LCase$(sEntryType) = "new order" And loOrders.ListRows.Count > 0 Then
        matchCheck = Application.Match(sOrderID, loOrders.ListColumns("Order_ID").DataBodyRange, 0)
        If Not IsError(matchCheck) Then
            MsgBox "Order ID '" & sOrderID & "' already exists in row " & matchCheck & " of tbl_ManualOrders." & vbCrLf & _
                   "Use Entry Type = 'SLA Adjustment' if updating an existing order.", vbExclamation, "Duplicate Order ID"
            Exit Sub
        End If
    End If

    ' --------------------------------------------------------------------------
    ' 4. Compute derived metrics inside VBA
    ' --------------------------------------------------------------------------
    sRecordID = "REC-" & Format$(loOrders.ListRows.Count + 1, "00000")
    dFreightRatio = CDbl(vFreight) / CDbl(vPrice)

    If LCase$(sStatus) = "delivered" And IsDate(vDeliveredDt) Then
        vBreachDays = DateDiff("d", CDate(vEstimatedDt), CDate(vDeliveredDt))
    Else
        vBreachDays = ""
    End If

    ' --------------------------------------------------------------------------
    ' 5. Freeze screen & append cleanly to tbl_ManualOrders (Zero Clipboard!)
    ' --------------------------------------------------------------------------
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    UnprotectSheetSafe wsData
    Set newRow = loOrders.ListRows.Add

    With newRow
        .Range(1, 1).Value = sRecordID
        .Range(1, 2).Value = sOrderID
        .Range(1, 3).Value = sEntryType
        .Range(1, 4).Value = CDate(vPurchaseDt)
        .Range(1, 5).Value = CDate(vEstimatedDt)
        If IsDate(vDeliveredDt) Then .Range(1, 6).Value = CDate(vDeliveredDt)
        .Range(1, 7).Value = LCase$(sStatus)
        .Range(1, 8).Value = sCustState
        .Range(1, 9).Value = sSellerState
        .Range(1, 10).Value = sCategory
        .Range(1, 11).Value = sPayType
        .Range(1, 12).Value = CDbl(vPrice)
        .Range(1, 13).Value = CDbl(vFreight)
        If Trim$(CStr(vReview)) <> "" Then .Range(1, 14).Value = CLng(vReview)
        .Range(1, 15).Value = vBreachDays
        .Range(1, 16).Value = dFreightRatio
        .Range(1, 17).Value = sNotes
        .Range(1, 18).Value = Now
    End With

    ProtectSheetSafe wsData, True

    ' Write Audit Log entry
    WriteAuditLog "MANUAL_SUBMIT", sOrderID, _
                  sEntryType & " | " & sSellerState & "->" & sCustState & " | BRL " & Format$(CDbl(vPrice), "#,##0.00")

    ' Reset form inputs cleanly
    ResetInputCells wsForm

    MsgBox "Record saved successfully!" & vbCrLf & vbCrLf & _
           "Record ID: " & sRecordID & vbCrLf & _
           "Order ID: " & sOrderID & vbCrLf & _
           "Freight Ratio: " & Format$(dFreightRatio, "0.0%"), vbInformation, "Entry Recorded"

CleanExit:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Exit Sub

CleanFail:
    If Not wsData Is Nothing Then ProtectSheetSafe wsData, True
    WriteAuditLog "SUBMIT_ERROR", sOrderID, "Err " & Err.Number & ": " & Err.Description
    MsgBox "Unexpected error (" & Err.Number & "): " & Err.Description, vbCritical, "Submission Error"
    Resume CleanExit
End Sub

' ==============================================================================
' Helper to clear all blue input cells without touching locked formulas
' ==============================================================================
Private Sub ResetInputCells(ByVal wsForm As Worksheet)
    UnprotectSheetSafe wsForm
    wsForm.Range("inp_OrderID,inp_EntryType,inp_OrderStatus,inp_PurchaseDate,inp_EstimatedDate," & _
                 "inp_DeliveredDate,inp_CustState,inp_SellerState,inp_Category,inp_PaymentType," & _
                 "inp_Price,inp_Freight,inp_ReviewScore,inp_Notes").ClearContents
    ProtectSheetSafe wsForm, False
End Sub

' ==============================================================================
' Macro attached to the "Clear Form" button
' ==============================================================================
Public Sub ClearEntryForm()
    Dim ans As VbMsgBoxResult
    ans = MsgBox("Clear all fields on the Order Entry Form?", vbQuestion + vbYesNo, "Confirm Clear")
    If ans = vbYes Then
        ResetInputCells ThisWorkbook.Worksheets("Order_Entry_Form")
    End If
End Sub

