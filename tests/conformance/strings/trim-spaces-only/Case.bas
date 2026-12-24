Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim n As Long
    n = Len(Trim$(vbTab & "  hi  "))
    Probe = CStr(VarType(n)) & "|" & CStr(n)
End Function
