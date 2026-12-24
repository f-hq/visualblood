Attribute VB_Name = "Case"
Option Explicit

Private Function InnerOverflow() As Long
    Dim a As Integer
    Dim b As Integer
    a = 2000
    b = 365
    InnerOverflow = a * b
End Function

Public Function Probe() As String
    Dim x As Long
    Dim errNum As Long
    On Error GoTo ErrHandler
    x = InnerOverflow()
    errNum = 0
    GoTo Done
ErrHandler:
    errNum = Err.Number
Done:
    On Error GoTo 0
    Probe = CStr(VarType(errNum)) & "|" & CStr(errNum)
End Function
