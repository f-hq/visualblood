Attribute VB_Name = "Case"
Option Explicit

Private Type Pair
    n As Long
    s As String
End Type

Public Function Probe() As String
    Dim fa(1 To 2) As Long, fs(1 To 2) As String, fu(1 To 2) As Pair, da() As Long
    fa(1) = 9
    fs(1) = "hi"
    fu(1).n = 5
    fu(1).s = "x"
    ReDim da(1 To 2)
    da(1) = 8
    Erase fa, fs, fu, da
    Dim ub As Long, errNum As Long
    On Error Resume Next
    ub = UBound(da)
    errNum = Err.Number
    On Error GoTo 0
    Probe = "8|" & CStr(fa(1)) & "|[" & fs(1) & "]|" & CStr(fu(1).n) & "|[" & fu(1).s & "]|" & CStr(errNum)
End Function
