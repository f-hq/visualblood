Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim errNum As Long
    On Error Resume Next
    Err.Clear
    Err.Raise 1001
    errNum = Err.Number
    On Error GoTo 0
    Probe = CStr(VarType(errNum)) & "|" & CStr(errNum)
End Function
