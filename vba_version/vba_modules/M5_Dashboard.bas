Attribute VB_Name = "M5_Dashboard"
Option Explicit

Public Sub Action_RunFullAnalysis()
    Dim wsItems As Worksheet
    On Error Resume Next
    Set wsItems = ThisWorkbook.Sheets(SHEET_ITEMS)
    On Error GoTo 0
    If wsItems Is Nothing Or LastRow(wsItems, 1) < 2 Then
        Dim ans As VbMsgBoxResult
        ans = MsgBox("Chua co data. Generate sample 150 items + BOM?", vbYesNo + vbQuestion, "Setup")
        If ans = vbYes Then
            Call GenerateAllSampleData
        Else
            Exit Sub
        End If
    End If

    Application.ScreenUpdating = False
    Call ClassifyAllItems              ' M1
    Call FindSubstitutionOpportunities ' M2
    Call ComputeDisposalRecommendations ' M3
    Application.ScreenUpdating = True

    MsgBox "Phan tich xong! Xem Aging_Output + Substitution_Opps + Disposal.", vbInformation
End Sub

Public Sub Action_GenerateSample()
    Call GenerateAllSampleData
End Sub

Public Sub Action_ClassifyAging()
    Call ClassifyAllItems
End Sub

Public Sub Action_FindSubstitutions()
    Call FindSubstitutionOpportunities
End Sub

Public Sub Action_ComputeDisposal()
    Call ComputeDisposalRecommendations
End Sub

Public Sub Action_ResetOutputs()
    Dim ans As VbMsgBoxResult
    ans = MsgBox("Xoa Aging + Substitution + Disposal output?", vbYesNo + vbQuestion, "Reset")
    If ans <> vbYes Then Exit Sub
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets(SHEET_AGING).Cells.Clear
    ThisWorkbook.Sheets(SHEET_SUBSTITUTION).Cells.Clear
    ThisWorkbook.Sheets(SHEET_DISPOSAL).Cells.Clear
    Application.DisplayAlerts = True
    On Error GoTo 0
    MsgBox "Reset xong.", vbInformation
End Sub
