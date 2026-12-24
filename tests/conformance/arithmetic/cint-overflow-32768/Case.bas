Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim n As Integer
    Dim errNum As Long
    On Error Resume Next
    Err.Clear
    n = CInt(32768)
    errNum = Err.Number
    On Error GoTo 0
    Probe = CStr(VarType(errNum)) & "|" & CStr(errNum)
End Function
