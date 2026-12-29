VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LateOps460"
Option Explicit

Public Function OptTest(Optional ByVal a As Variant, Optional ByVal n As Long = 4) As String
    OptTest = CStr(IsMissing(a)) & ":" & CStr(a) & ":" & CStr(n)
End Function

Public Function JoinAll(ByVal sep As String, ParamArray items() As Variant) As String
    Dim i As Long, out As String
    For i = LBound(items) To UBound(items)
        If i > LBound(items) Then out = out & sep
        out = out & CStr(items(i))
    Next i
    JoinAll = out
End Function
