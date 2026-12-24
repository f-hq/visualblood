Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long
    Dim count As Long
    count = 0
    For i = 5 To 1
        count = count + 1
    Next i
    Probe = CStr(VarType(count)) & "|" & CStr(count)
End Function
