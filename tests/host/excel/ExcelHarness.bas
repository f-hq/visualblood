Attribute VB_Name = "ExcelHarness"
Option Explicit

' Runs all scenarios of ExcelScenarios.bas in a fresh workbook inside Microsoft Excel
' and returns a multi-line report with one block per scenario.

Public Function RunAllScenarios(ByVal scenarioList As String) As String
    Dim names As Variant
    Dim i As Long
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim entry As String
    Dim answer As Variant
    Dim errNum As Long
    Dim errDesc As String
    Dim block As String
    Dim out As String

    names = Split(scenarioList, "|")
    For i = LBound(names) To UBound(names)
        entry = Trim$(CStr(names(i)))
        If Len(entry) = 0 Then GoTo NextScenario
        Set wb = Workbooks.Add(xlWBATWorksheet)
        Set ws = wb.Worksheets(1)
        ws.Name = "Sheet1"
        ws.Activate
        answer = Empty
        errNum = 0
        errDesc = ""
        On Error Resume Next
        answer = Application.Run(entry)
        errNum = Err.Number
        errDesc = Err.Description
        Err.Clear
        On Error GoTo 0

        block = "SCENARIO|" & entry & vbLf
        block = block & "error|" & CStr(errNum) & "|" & ToHex(errDesc) & vbLf
        block = block & "answer|" & ToHex(CStr(answer)) & vbLf
        block = block & "sheets|" & SheetList(wb) & vbLf
        block = block & "cells|" & DumpCells(wb) & vbLf
        wb.Close SaveChanges:=False
        out = out & block
NextScenario:
    Next i
    RunAllScenarios = out
End Function

Private Function SheetList(ByVal wb As Workbook) As String
    Dim i As Long
    Dim s As String
    For i = 1 To wb.Worksheets.Count
        If i > 1 Then s = s & ","
        s = s & wb.Worksheets(i).Name
    Next i
    SheetList = s
End Function

Private Function DumpCells(ByVal wb As Workbook) As String
    Dim ws As Worksheet
    Dim ur As Range
    Dim r As Long, c As Long
    Dim cell As Range
    Dim s As String
    Dim b As String
    Dim f As String
    For Each ws In wb.Worksheets
        Set ur = ws.UsedRange
        If ur Is Nothing Then GoTo NextWs
        For r = ur.Row To ur.Row + ur.Rows.Count - 1
            For c = ur.Column To ur.Column + ur.Columns.Count - 1
                Set cell = ws.Cells(r, c)
                If Not IsEmpty(cell.Value) Or cell.Font.Bold = True Then
                    If Len(s) > 0 Then s = s & ";"
                    b = IIf(cell.Font.Bold = True, "b", "-")
                    f = ""
                    If Left$(CStr(cell.Formula), 1) = "=" Then f = CStr(cell.Formula)
                    s = s & ws.Name & "!" & cell.Address(False, False) & "=" & CStr(VarType(cell.Value)) & ":" & ToHex(CStr(cell.Value)) & ":" & b & ":" & ToHex(f)
                End If
            Next c
        Next r
NextWs:
    Next ws
    DumpCells = s
End Function

Private Function ToHex(ByVal text As String) As String
    Dim i As Long
    For i = 1 To Len(text)
        ToHex = ToHex & Right$("000" & Hex$(AscW(Mid$(text, i, 1))), 4)
    Next i
End Function
