Attribute VB_Name = "M4_SampleData"
Option Explicit

' ============================================================
' M4_SampleData - Generate Items + Inventory + BOM
' ============================================================
' Smaller scale than Python (150 items × 20 models) for VBA performance.
' ============================================================

Public Sub GenerateAllSampleData()
    Call GenerateItemMaster
    Call GenerateInventory
    Call GenerateBOM
    MsgBox "Da generate Item_Master (150), Inventory (150), BOM (20 models). Bay gio bam 'Classify Aging'.", vbInformation
End Sub

Private Sub GenerateItemMaster()
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet(SHEET_ITEMS)
    ws.Cells.Clear
    WriteHeader ws, Array("item_id", "item_name", "material", "size_class", "tolerance_grade", "unit_price")

    Dim materials As Variant: materials = Array("Steel-A36", "Steel-A105", "Aluminum-6061", "Aluminum-7075", _
        "Plastic-ABS", "Plastic-POM", "Plastic-PEEK", "Copper", "Brass")
    Dim sizeClasses As Variant: sizeClasses = Array("XS", "S", "M", "L", "XL")
    Dim toleranceGrades As Variant: toleranceGrades = Array("H7", "H8", "H9", "H10", "Coarse")

    Randomize 42
    Dim i As Long
    Dim numItems As Long: numItems = 150

    For i = 1 To numItems
        ws.Cells(i + 1, 1).Value = "ITM" & Format(i, "00000")
        ws.Cells(i + 1, 2).Value = "Component " & i
        ws.Cells(i + 1, 3).Value = materials(Int(Rnd() * 9))
        ws.Cells(i + 1, 4).Value = sizeClasses(Int(Rnd() * 5))
        ws.Cells(i + 1, 5).Value = toleranceGrades(Int(Rnd() * 5))
        ' Unit price lognormal-ish (1-200 typical)
        ws.Cells(i + 1, 6).Value = Round(Exp(2.5 + (Rnd() - 0.5) * 2), 2)
    Next i
    ws.Range("F2:F" & (numItems + 1)).NumberFormat = "$0.00"
    AutoFitAllColumns ws
End Sub

Private Sub GenerateInventory()
    Dim wsItems As Worksheet, ws As Worksheet
    Set wsItems = ThisWorkbook.Sheets(SHEET_ITEMS)
    Set ws = GetOrCreateSheet(SHEET_INVENTORY)
    ws.Cells.Clear
    WriteHeader ws, Array("item_id", "on_hand_qty", "avg_monthly_demand", "last_12m_total_demand", "last_3m_demand", "underlying_profile")

    Dim lastR As Long: lastR = LastRow(wsItems, 1)
    Randomize 43
    Dim r As Long
    For r = 2 To lastR
        Dim iid As String: iid = CStr(wsItems.Cells(r, 1).Value)
        Dim profile As String
        Dim pr As Double: pr = Rnd()
        Dim avgDemand As Double, onHand As Double
        If pr < 0.6 Then
            profile = "in_line"
            avgDemand = 50 + Rnd() * 450
            onHand = avgDemand * (2 + Rnd() * 3)
        ElseIf pr < 0.8 Then
            profile = "slow_moving"
            avgDemand = 2 + Rnd() * 28
            onHand = avgDemand * (8 + Rnd() * 10)
        ElseIf pr < 0.9 Then
            profile = "excess"
            avgDemand = 20 + Rnd() * 80
            onHand = avgDemand * (15 + Rnd() * 15)
        Else
            profile = "obsolete"
            avgDemand = 0
            onHand = 50 + Rnd() * 1950
        End If
        Dim total12m As Double: total12m = avgDemand * 12
        Dim last3m As Double: last3m = avgDemand * 3
        If profile = "obsolete" Then last3m = 0

        ws.Cells(r, 1).Value = iid
        ws.Cells(r, 2).Value = Round(onHand, 0)
        ws.Cells(r, 3).Value = Round(avgDemand, 2)
        ws.Cells(r, 4).Value = Round(total12m, 0)
        ws.Cells(r, 5).Value = Round(last3m, 0)
        ws.Cells(r, 6).Value = profile
    Next r
    AutoFitAllColumns ws
End Sub

Private Sub GenerateBOM()
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet(SHEET_BOM)
    ws.Cells.Clear
    WriteHeader ws, Array("model_id", "item_id", "qty_per_unit_model")

    Randomize 44
    Dim numModels As Long: numModels = 20
    Dim numItemsTotal As Long: numItemsTotal = 150
    Dim outRow As Long: outRow = 2

    Dim m As Long
    For m = 1 To numModels
        Dim modelId As String: modelId = "MDL" & Format(m, "0000")
        Dim numItemsThisModel As Long: numItemsThisModel = 5 + Int(Rnd() * 6)
        Dim usedThisModel As Object
        Set usedThisModel = CreateObject("Scripting.Dictionary")
        Dim added As Long: added = 0
        Dim attempts As Long: attempts = 0
        Do While added < numItemsThisModel And attempts < 50
            Dim itemIdx As Long: itemIdx = Int(Rnd() * numItemsTotal) + 1
            Dim itemId As String: itemId = "ITM" & Format(itemIdx, "00000")
            If Not usedThisModel.Exists(itemId) Then
                usedThisModel.Add itemId, True
                ws.Cells(outRow, 1).Value = modelId
                ws.Cells(outRow, 2).Value = itemId
                ws.Cells(outRow, 3).Value = 1 + Int(Rnd() * 4)
                outRow = outRow + 1
                added = added + 1
            End If
            attempts = attempts + 1
        Loop
    Next m

    AutoFitAllColumns ws
End Sub
