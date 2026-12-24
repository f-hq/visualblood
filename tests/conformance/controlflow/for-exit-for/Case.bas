Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long
    For i = 1 To 10
        If i = 4 Then Exit For
    Next i
    Probe = CStr(VarType(i)) & "|" & CStr(i)
End Function
