Attribute VB_Name = "M3_DisposalCalculator"
Option Explicit

' ============================================================
' M3_DisposalCalculator - Economic decision tree for excess
' ============================================================

Public Const HOLDING_RATE_ANNUAL As Double = 0.25
Public Const DESTRUCTION_COST_PER_UNIT As Double = 0.5
Public Const SALVAGE_RATE As Double = 0.1

' --- UDF: Recommend disposal action ---
Public Function RecommendDisposal( _
    ByVal inventoryValue As Double, _
    ByVal onHandQty As Double, _
    ByVal hasSubstitution As Boolean) As String
    If hasSubstitution Then
        RecommendDisposal = "SUBSTITUTE_IN_OTHER_MODEL"
        Exit Function
    End If
    Dim holdingCost As Double: holdingCost = inventoryValue * HOLDING_RATE_ANNUAL
    Dim destroyCost As Double: destroyCost = onHandQty * DESTRUCTION_COST_PER_UNIT
    Dim salvage As Double: salvage = inventoryValue * SALVAGE_RATE

    If salvage > destroyCost Then
        RecommendDisposal = "LIQUIDATE"
    ElseIf holdingCost > destroyCost Then
        RecommendDisposal = "DESTROY"
    Else
        RecommendDisposal = "HOLD_AND_MONITOR"
    End If
End Function

Public Sub ComputeDisposalRecommendations()
    Dim wsAging As Worksheet, wsSubs As Worksheet, wsOut As Worksheet
    On Error Resume Next
    Set wsAging = ThisWorkbook.Sheets(SHEET_AGING)
    Set wsSubs = ThisWorkbook.Sheets(SHEET_SUBSTITUTION)
    On Error GoTo 0
    If wsAging Is Nothing Then
        MsgBox "Run 'Classify Aging' truoc.", vbExclamation
        Exit Sub
    End If

    ' Build set of items with substitution opportunities
    Dim subsSet As Object
    Set subsSet = CreateObject("Scripting.Dictionary")
    If Not wsSubs Is Nothing Then
        Dim lastSubsR As Long: lastSubsR = LastRow(wsSubs, 1)
        Dim r As Long
        For r = 2 To lastSubsR
            Dim id As String: id = CStr(wsSubs.Cells(r, 1).Value)
            If id <> "" And Not subsSet.Exists(id) Then subsSet.Add id, True
        Next r
    End If

    Set wsOut = GetOrCreateSheet(SHEET_DISPOSAL)
    wsOut.Cells.Clear
    WriteHeader wsOut, Array( _
        "item_id", "aging_bucket", "on_hand_qty", "inventory_value", _
        "annual_holding_cost", "destruction_total_cost", "salvage_value", _
        "has_substitution", "recommendation" _
    )

    Dim lastAgingR As Long: lastAgingR = LastRow(wsAging, 1)
    Dim outRow As Long: outRow = 2

    Dim ar As Long
    For ar = 2 To lastAgingR
        Dim bucket As String: bucket = CStr(wsAging.Cells(ar, 10).Value)
        If bucket <> "Excess" And bucket <> "Obsolete" Then GoTo NextR
        Dim onHand As Double: onHand = CDbl(wsAging.Cells(ar, 2).Value)
        If onHand <= 0 Then GoTo NextR

        Dim iid As String: iid = CStr(wsAging.Cells(ar, 1).Value)
        Dim invValue As Double: invValue = CDbl(wsAging.Cells(ar, 9).Value)
        Dim hasSub As Boolean: hasSub = subsSet.Exists(iid)
        Dim holdingCost As Double: holdingCost = invValue * HOLDING_RATE_ANNUAL
        Dim destroyCost As Double: destroyCost = onHand * DESTRUCTION_COST_PER_UNIT
        Dim salvage As Double: salvage = invValue * SALVAGE_RATE
        Dim recommendation As String: recommendation = RecommendDisposal(invValue, onHand, hasSub)

        With wsOut
            .Cells(outRow, 1).Value = iid
            .Cells(outRow, 2).Value = bucket
            .Cells(outRow, 3).Value = onHand
            .Cells(outRow, 4).Value = Round(invValue, 0)
            .Cells(outRow, 5).Value = Round(holdingCost, 0)
            .Cells(outRow, 6).Value = Round(destroyCost, 0)
            .Cells(outRow, 7).Value = Round(salvage, 0)
            .Cells(outRow, 8).Value = hasSub
            .Cells(outRow, 9).Value = recommendation
        End With

        outRow = outRow + 1
NextR:
    Next ar

    wsOut.Range("D2:G" & (outRow - 1)).NumberFormat = "$#,##0"

    ' Sort by annual_holding_cost desc
    If outRow > 2 Then
        wsOut.Range("A2:I" & (outRow - 1)).Sort _
            Key1:=wsOut.Range("E2"), Order1:=xlDescending, Header:=xlNo
    End If

    AutoFitAllColumns wsOut
    Call ApplyDisposalFormatting(wsOut, outRow - 1)

    LogInfo "INFO", "M3.ComputeDisposalRecommendations", (outRow - 2) & " items"
    MsgBox "Disposal recommendations: " & (outRow - 2) & " items. Xem '" & SHEET_DISPOSAL & "'.", vbInformation
End Sub

Private Sub ApplyDisposalFormatting(ByVal ws As Worksheet, ByVal lastRow As Long)
    Dim r As Long
    For r = 2 To lastRow
        Dim rec As String: rec = CStr(ws.Cells(r, 9).Value)
        Select Case rec
            Case "SUBSTITUTE_IN_OTHER_MODEL"
                ws.Cells(r, 9).Interior.Color = RGB(56, 142, 60)
                ws.Cells(r, 9).Font.Color = RGB(255, 255, 255)
            Case "LIQUIDATE"
                ws.Cells(r, 9).Interior.Color = RGB(25, 118, 210)
                ws.Cells(r, 9).Font.Color = RGB(255, 255, 255)
            Case "DESTROY"
                ws.Cells(r, 9).Interior.Color = RGB(211, 47, 47)
                ws.Cells(r, 9).Font.Color = RGB(255, 255, 255)
            Case "HOLD_AND_MONITOR"
                ws.Cells(r, 9).Interior.Color = RGB(245, 124, 0)
                ws.Cells(r, 9).Font.Color = RGB(255, 255, 255)
        End Select
        ws.Cells(r, 9).Font.Bold = True
    Next r
End Sub
