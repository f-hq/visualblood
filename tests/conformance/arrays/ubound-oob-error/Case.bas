Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim items(-2 To 3) As Integer
    Dim x As Integer
    Dim errNum As Long
    On Error Resume Next
    Err.Clear
    x = items(4)
    errNum = Err.Number
    On Error GoTo 0
    Probe = CStr(VarType(errNum)) & "|" & CStr(errNum)
End Function
