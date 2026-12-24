Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long
    Dim s As String
    s = ""
    For i = 5 To 1 Step -2
        If s <> "" Then s = s & ","
        s = s & CStr(i)
    Next i
    Probe = CStr(VarType(s)) & "|" & s
End Function
