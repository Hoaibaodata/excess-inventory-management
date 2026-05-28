Attribute VB_Name = "M0_Helpers"
Option Explicit

Public Const SHEET_ITEMS As String = "Item_Master"
Public Const SHEET_INVENTORY As String = "Inventory"
Public Const SHEET_BOM As String = "BOM"
Public Const SHEET_AGING As String = "Aging_Output"
Public Const SHEET_SUBSTITUTION As String = "Substitution_Opps"
Public Const SHEET_DISPOSAL As String = "Disposal"
Public Const SHEET_DASHBOARD As String = "Dashboard"
Public Const SHEET_LOG As String = "Log"

' Aging bucket thresholds (months of forward cover)
Public Const THRESHOLD_INLINE_MAX As Double = 6#
Public Const THRESHOLD_SLOWMOVING_MAX As Double = 12#
Public Const THRESHOLD_EXCESS_MAX As Double = 24#

Public Function GetOrCreateSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = sheetName
    End If
    Set GetOrCreateSheet = ws
End Function

Public Function LastRow(ByVal ws As Worksheet, Optional ByVal col As Long = 1) As Long
    LastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

Public Sub WriteHeader(ByVal ws As Worksheet, ByVal headers As Variant)
    Dim i As Long
    For i = LBound(headers) To UBound(headers)
        With ws.Cells(1, i + 1)
            .Value = headers(i)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(31, 78, 121)
        End With
    Next i
    ws.Rows(1).RowHeight = 22
    ws.Range(ws.Cells(1, 1), ws.Cells(1, UBound(headers) + 1)).AutoFilter
End Sub

Public Sub LogInfo(ByVal level As String, ByVal source As String, ByVal msg As String)
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet(SHEET_LOG)
    Dim nextRow As Long
    nextRow = LastRow(ws, 1) + 1
    If nextRow = 2 And ws.Cells(1, 1).Value = "" Then
        WriteHeader ws, Array("Timestamp", "Level", "Source", "Message")
        nextRow = 2
    End If
    ws.Cells(nextRow, 1).Value = Format(Now, "yyyy-mm-dd hh:nn:ss")
    ws.Cells(nextRow, 2).Value = level
    ws.Cells(nextRow, 3).Value = source
    ws.Cells(nextRow, 4).Value = msg
End Sub

Public Sub AutoFitAllColumns(ByVal ws As Worksheet)
    ws.Cells.EntireColumn.AutoFit
End Sub
