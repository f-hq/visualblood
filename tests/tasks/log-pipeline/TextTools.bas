Attribute VB_Name = "TextTools"
Option Explicit

' Cuts the first line off `rest`. Returns False when nothing is left.
Public Function TakeLine(ByRef rest As String, ByRef line As String) As Boolean
    Dim pos As Long
    If Len(rest) = 0 Then Exit Function
    pos = InStr(1, rest, vbLf)
    If pos = 0 Then
        line = rest
        rest = ""
    Else
        line = Left$(rest, pos - 1)
        rest = Mid$(rest, pos + 1)
    End If
    TakeLine = True
End Function

' The value after `name=`, up to the next space. A line without the field raises an error.
Public Function Field(ByVal line As String, ByVal name As String) As String
    Dim from As Long
    Dim last As Long
    from = InStr(1, line, " " & name & "=")
    If from = 0 Then Err.Raise vbObjectError + 1, "TextTools", "no field " & name
    from = from + Len(name) + 2
    last = InStr(from, line & " ", " ")
    Field = Mid$(line, from, last - from)
End Function
