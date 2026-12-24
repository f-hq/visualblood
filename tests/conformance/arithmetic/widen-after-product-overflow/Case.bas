Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Integer
    Dim b As Integer
    Dim x As Long
    Dim errNum As Long
    a = 2000
    b = 365
    On Error Resume Next
    Err.Clear
    x = CLng(a * b)
    errNum = Err.Number
    On Error GoTo 0
    Probe = CStr(VarType(errNum)) & "|" & CStr(errNum)
End Function
