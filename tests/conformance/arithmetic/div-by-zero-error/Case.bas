Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim v As Variant
    Dim errNum As Long
    On Error Resume Next
    Err.Clear
    v = 1 / 0
    errNum = Err.Number
    On Error GoTo 0
    Probe = CStr(VarType(errNum)) & "|" & CStr(errNum)
End Function
