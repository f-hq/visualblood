Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long
    i = 0
    Do While i < 10
        i = i + 1
        If i = 4 Then Exit Do
    Loop
    Probe = CStr(VarType(i)) & "|" & CStr(i)
End Function
