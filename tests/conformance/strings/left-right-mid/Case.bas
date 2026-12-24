Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = Left$("VisualBlood", 6) & "-" & Mid$("VisualBlood", 7, 5)
    Probe = CStr(VarType(s)) & "|" & s
End Function
