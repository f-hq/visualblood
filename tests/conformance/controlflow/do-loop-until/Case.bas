Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long
    i = 0
    Do
        i = i + 1
    Loop Until i >= 3
    Probe = CStr(VarType(i)) & "|" & CStr(i)
End Function
