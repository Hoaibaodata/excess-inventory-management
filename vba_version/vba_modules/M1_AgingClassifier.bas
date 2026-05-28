Attribute VB_Name = "M1_AgingClassifier"
Option Explicit

' ============================================================
' M1_AgingClassifier - Classify items into 4 aging buckets
' ============================================================
' In-line < 6m, Slow-moving 6-12m, Excess 12-24m, Obsolete >24m or 0 demand
' ============================================================

' --- UDF: Classify aging given forward cover months + is_in_bom + zero_demand ---
Public Function ClassifyAging( _
    ByVal forwardCoverMonths As Double, _
    ByVal isInBOM As Boolean, _
    ByVal zeroRecentDemand As Boolean) As String
    If (zeroRecentDemand And Not isInBOM) Or forwardCoverMonths > THRESHOLD_EXCESS_MAX Then
        ClassifyAging = "Obsolete"
    ElseIf forwardCoverMonths > THRESHOLD_SLOWMOVING_MAX Then
        ClassifyAging = "Excess"
    ElseIf forwardCoverMonths > THRESHOLD_INLINE_MAX Then
        ClassifyAging = "Slow-moving"
    Else
        ClassifyAging = "In-line"
    End If
End Function

' --- Main: classify all items, write to Aging_Output ---
Public Sub ClassifyAllItems()
    Dim wsItems As Worksheet, wsInv As Worksheet, wsBOM As Worksheet, wsOut As Worksheet
    On Error Resume Next
    Set wsItems = ThisWorkbook.Sheets(SHEET_ITEMS)
    Set wsInv = ThisWorkbook.Sheets(SHEET_INVENTORY)
    Set wsBOM = ThisWorkbook.Sheets(SHEET_BOM)
    On Error GoTo 0

    If wsItems Is Nothing Or wsInv Is Nothing Or wsBOM Is Nothing Then
        MsgBox "Thieu sheet (Item_Master/Inventory/BOM). Generate sample truoc.", vbExclamation
        Exit Sub
    End If

    ' Build set of items in active BOM
    Dim bomSet As Object
    Set bomSet = CreateObject("Scripting.Dictionary")
    Dim lastBomR As Long: lastBomR = LastRow(wsBOM, 1)
    Dim r As Long
    For r = 2 To lastBomR
        Dim itemId As String: itemId = CStr(wsBOM.Cells(r, 2).Value)
        If itemId <> "" And Not bomSet.Exists(itemId) Then
            bomSet.Add itemId, True
        End If
    Next r

    ' Build price lookup
    Dim priceMap As Object
    Set priceMap = CreateObject("Scripting.Dictionary")
    Dim lastItemsR As Long: lastItemsR = LastRow(wsItems, 1)
    For r = 2 To lastItemsR
        Dim iid As String: iid = CStr(wsItems.Cells(r, 1).Value)
        If iid <> "" Then priceMap.Add iid, CDbl(wsItems.Cells(r, 6).Value)
    Next r

    ' Output sheet
    Set wsOut = GetOrCreateSheet(SHEET_AGING)
    wsOut.Cells.Clear

    WriteHeader wsOut, Array( _
        "item_id", "on_hand_qty", "avg_monthly_demand", "last_3m_demand", _
        "forward_cover_months", "is_in_active_bom", "zero_recent_demand", _
        "unit_price", "inventory_value", "aging_bucket" _
    )

    Dim lastInvR As Long: lastInvR = LastRow(wsInv, 1)
    Dim outRow As Long: outRow = 2

    For r = 2 To lastInvR
        Dim iid2 As String: iid2 = CStr(wsInv.Cells(r, 1).Value)
        If iid2 = "" Then GoTo NextR
        Dim onHand As Double: onHand = CDbl(wsInv.Cells(r, 2).Value)
        Dim avgDemand As Double: avgDemand = CDbl(wsInv.Cells(r, 3).Value)
        Dim last3m As Double: last3m = CDbl(wsInv.Cells(r, 5).Value)

        Dim forwardCover As Double
        If avgDemand > 0 Then
            forwardCover = onHand / avgDemand
        Else
            forwardCover = 999
        End If

        Dim isInBOM As Boolean: isInBOM = bomSet.Exists(iid2)
        Dim zeroDemand As Boolean: zeroDemand = (last3m = 0)
        Dim bucket As String: bucket = ClassifyAging(forwardCover, isInBOM, zeroDemand)

        Dim price As Double
        If priceMap.Exists(iid2) Then price = priceMap(iid2)
        Dim invValue As Double: invValue = onHand * price

        With wsOut
            .Cells(outRow, 1).Value = iid2
            .Cells(outRow, 2).Value = onHand
            .Cells(outRow, 3).Value = avgDemand
            .Cells(outRow, 4).Value = last3m
            .Cells(outRow, 5).Value = Round(forwardCover, 1)
            .Cells(outRow, 6).Value = isInBOM
            .Cells(outRow, 7).Value = zeroDemand
            .Cells(outRow, 8).Value = price
            .Cells(outRow, 9).Value = Round(invValue, 2)
            .Cells(outRow, 10).Value = bucket
        End With

        outRow = outRow + 1
NextR:
    Next r

    ' Format value columns as currency
    wsOut.Range("H2:H" & (outRow - 1)).NumberFormat = "$#,##0.00"
    wsOut.Range("I2:I" & (outRow - 1)).NumberFormat = "$#,##0"

    AutoFitAllColumns wsOut
    Call ApplyAgingFormatting(wsOut, outRow - 1)

    ' Summary aggregation on a sub-table at right
    Call WriteAgingSummary(wsOut, outRow - 1)

    LogInfo "INFO", "M1.ClassifyAllItems", (outRow - 2) & " items classified"
    MsgBox "Classified " & (outRow - 2) & " items. Xem sheet '" & SHEET_AGING & "'.", vbInformation
End Sub

Private Sub WriteAgingSummary(ByVal ws As Worksheet, ByVal lastDataRow As Long)
    ' Write summary at column L
    ws.Cells(1, 12).Value = "Bucket"
    ws.Cells(1, 13).Value = "Count"
    ws.Cells(1, 14).Value = "Total Value"
    Dim i As Long
    For i = 12 To 14
        ws.Cells(1, i).Font.Bold = True
        ws.Cells(1, i).Interior.Color = RGB(31, 78, 121)
        ws.Cells(1, i).Font.Color = RGB(255, 255, 255)
    Next i

    Dim buckets As Variant
    buckets = Array("In-line", "Slow-moving", "Excess", "Obsolete")
    Dim b As Long
    For b = 0 To UBound(buckets)
        Dim cnt As Long: cnt = Application.WorksheetFunction.CountIf( _
            ws.Range("J2:J" & lastDataRow), buckets(b))
        Dim val As Double
        val = Application.WorksheetFunction.SumIfs( _
            ws.Range("I2:I" & lastDataRow), _
            ws.Range("J2:J" & lastDataRow), buckets(b))
        ws.Cells(b + 2, 12).Value = buckets(b)
        ws.Cells(b + 2, 13).Value = cnt
        ws.Cells(b + 2, 14).Value = val
        ws.Cells(b + 2, 14).NumberFormat = "$#,##0"
    Next b
End Sub

Private Sub ApplyAgingFormatting(ByVal ws As Worksheet, ByVal lastRow As Long)
    Dim r As Long
    For r = 2 To lastRow
        Dim bucket As String: bucket = CStr(ws.Cells(r, 10).Value)
        Select Case bucket
            Case "In-line"
                ws.Cells(r, 10).Interior.Color = RGB(56, 142, 60)
                ws.Cells(r, 10).Font.Color = RGB(255, 255, 255)
            Case "Slow-moving"
                ws.Cells(r, 10).Interior.Color = RGB(251, 192, 45)
                ws.Cells(r, 10).Font.Color = RGB(0, 0, 0)
            Case "Excess"
                ws.Cells(r, 10).Interior.Color = RGB(245, 124, 0)
                ws.Cells(r, 10).Font.Color = RGB(255, 255, 255)
            Case "Obsolete"
                ws.Cells(r, 10).Interior.Color = RGB(211, 47, 47)
                ws.Cells(r, 10).Font.Color = RGB(255, 255, 255)
        End Select
        ws.Cells(r, 10).Font.Bold = True
    Next r
End Sub
