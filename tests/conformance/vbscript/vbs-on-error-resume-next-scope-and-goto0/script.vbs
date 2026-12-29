Option Explicit
Function SafeDiv(a, b)
    On Error Resume Next
    Dim r
    r = a / b
    If Err.Number <> 0 Then
        SafeDiv = "E" & Err.Number
        Err.Clear
    Else
        SafeDiv = CStr(r)
    End If
End Function

Sub RaiseCustom()
    Err.Raise 1234, "MySrc", "MyDesc"
End Sub

Dim r1, r2, caught, afterZero
r1 = SafeDiv(10, 2)
r2 = SafeDiv(10, 0)
On Error Resume Next
Err.Clear
RaiseCustom
caught = Err.Number & ":" & Err.Source & ":" & Err.Description
On Error GoTo 0
afterZero = Err.Number
WScript.Echo r1 & "," & r2 & "|" & caught & "|" & afterZero
