Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim pos As Long
    pos = InStr(1, "VisualBlood", "Blood")
    Probe = CStr(VarType(pos)) & "|" & CStr(pos)
End Function
