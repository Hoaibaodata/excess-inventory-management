Attribute VB_Name = "M2_SubstitutionFinder"
Option Explicit

' ============================================================
' M2_SubstitutionFinder - Find substitution opportunities
' ============================================================
' Items match if >=2 of 3 specs match (material, size_class, tolerance_grade)
' For each Excess/Obsolete item, find Models that use a matching item
' ============================================================

Public Sub FindSubstitutionOpportunities()
    Dim wsItems As Worksheet, wsBOM As Worksheet, wsAging As Worksheet, wsOut As Worksheet
    On Error Resume Next
    Set wsItems = ThisWorkbook.Sheets(SHEET_ITEMS)
    Set wsBOM = ThisWorkbook.Sheets(SHEET_BOM)
    Set wsAging = ThisWorkbook.Sheets(SHEET_AGING)
    On Error GoTo 0

    If wsItems Is Nothing Or wsBOM Is Nothing Or wsAging Is Nothing Then
        MsgBox "Thieu sheet. Run 'Classify Aging' truoc.", vbExclamation
        Exit Sub
    End If

    ' Build item -> specs map (material, size, tolerance)
    Dim itemSpecs As Object
    Set itemSpecs = CreateObject("Scripting.Dictionary")
    Dim lastItemR As Long: lastItemR = LastRow(wsItems, 1)
    Dim r As Long
    For r = 2 To lastItemR
        Dim iid As String: iid = CStr(wsItems.Cells(r, 1).Value)
        If iid <> "" Then
            Dim specs As Object
            Set specs = CreateObject("Scripting.Dictionary")
            specs.Add "material", CStr(wsItems.Cells(r, 3).Value)
            specs.Add "size_class", CStr(wsItems.Cells(r, 4).Value)
            specs.Add "tolerance_grade", CStr(wsItems.Cells(r, 5).Value)
            specs.Add "unit_price", CDbl(wsItems.Cells(r, 6).Value)
            itemSpecs.Add iid, specs
        End If
    Next r

    ' Get list of excess/obsolete items with on_hand > 0
    Dim excessItems As Object
    Set excessItems = CreateObject("Scripting.Dictionary")
    Dim lastAgingR As Long: lastAgingR = LastRow(wsAging, 1)
    For r = 2 To lastAgingR
        Dim bucket As String: bucket = CStr(wsAging.Cells(r, 10).Value)
        Dim onHand As Double: onHand = CDbl(wsAging.Cells(r, 2).Value)
        If (bucket = "Excess" Or bucket = "Obsolete") And onHand > 0 Then
            Dim eid As String: eid = CStr(wsAging.Cells(r, 1).Value)
            Dim entry As Object
            Set entry = CreateObject("Scripting.Dictionary")
            entry.Add "on_hand", onHand
            entry.Add "bucket", bucket
            excessItems.Add eid, entry
        End If
    Next r

    ' For each excess item, find models that use OTHER items with >=2/3 spec match
    Set wsOut = GetOrCreateSheet(SHEET_SUBSTITUTION)
    wsOut.Cells.Clear
    WriteHeader wsOut, Array( _
        "excess_item_id", "aging_bucket", "excess_on_hand", _
        "candidate_model_id", "original_item_id", "similarity_score", _
        "excess_unit_price", "potential_value_consumed" _
    )

    Dim outRow As Long: outRow = 2
    Dim lastBomR As Long: lastBomR = LastRow(wsBOM, 1)
    Dim maxResults As Long: maxResults = 50

    Dim eKey As Variant
    For Each eKey In excessItems.Keys
        If outRow > maxResults + 1 Then Exit For
        Dim excessId As String: excessId = CStr(eKey)
        If Not itemSpecs.Exists(excessId) Then GoTo NextExcess
        Dim excessSpecs As Object: Set excessSpecs = itemSpecs(excessId)
        Dim excessOnHand As Double: excessOnHand = excessItems(excessId)("on_hand")
        Dim excessBucket As String: excessBucket = excessItems(excessId)("bucket")
        Dim excessPrice As Double: excessPrice = excessSpecs("unit_price")

        ' Iterate BOM, check each item used in models
        Dim b As Long
        For b = 2 To lastBomR
            If outRow > maxResults + 1 Then Exit For
            Dim modelId As String: modelId = CStr(wsBOM.Cells(b, 1).Value)
            Dim usedItemId As String: usedItemId = CStr(wsBOM.Cells(b, 2).Value)
            If usedItemId = excessId Then GoTo NextBom  ' skip self
            If Not itemSpecs.Exists(usedItemId) Then GoTo NextBom

            Dim usedSpecs As Object: Set usedSpecs = itemSpecs(usedItemId)
            Dim matchCount As Long: matchCount = 0
            If excessSpecs("material") = usedSpecs("material") Then matchCount = matchCount + 1
            If excessSpecs("size_class") = usedSpecs("size_class") Then matchCount = matchCount + 1
            If excessSpecs("tolerance_grade") = usedSpecs("tolerance_grade") Then matchCount = matchCount + 1

            If matchCount >= 2 Then
                Dim similarity As Double: similarity = matchCount / 3#
                Dim potentialValue As Double: potentialValue = excessOnHand * excessPrice
                With wsOut
                    .Cells(outRow, 1).Value = excessId
                    .Cells(outRow, 2).Value = excessBucket
                    .Cells(outRow, 3).Value = excessOnHand
                    .Cells(outRow, 4).Value = modelId
                    .Cells(outRow, 5).Value = usedItemId
                    .Cells(outRow, 6).Value = Round(similarity, 3)
                    .Cells(outRow, 7).Value = Round(excessPrice, 2)
                    .Cells(outRow, 8).Value = Round(potentialValue, 0)
                End With
                outRow = outRow + 1
            End If
NextBom:
        Next b
NextExcess:
    Next eKey

    wsOut.Range("G2:G" & (outRow - 1)).NumberFormat = "$0.00"
    wsOut.Range("H2:H" & (outRow - 1)).NumberFormat = "$#,##0"

    ' Sort by potential value desc
    If outRow > 2 Then
        wsOut.Range("A2:H" & (outRow - 1)).Sort _
            Key1:=wsOut.Range("H2"), Order1:=xlDescending, _
            Key2:=wsOut.Range("F2"), Order2:=xlDescending, _
            Header:=xlNo
    End If

    AutoFitAllColumns wsOut

    LogInfo "INFO", "M2.FindSubstitutionOpportunities", (outRow - 2) & " opportunities"
    MsgBox "Found " & (outRow - 2) & " substitution opportunities. Xem sheet '" & SHEET_SUBSTITUTION & "'.", vbInformation
End Sub
