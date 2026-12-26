Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a() As String
    Dim a2() As String
    Dim v As Variant
    Dim nums() As Long
    Dim src(0 To 1) As Long
    Dim vArr As Variant
    Dim errNo As Long

    a = Split("x,y", ",")
    v = Split("x,y", ",")
    a2 = v

    On Error Resume Next
    nums = Array(1, 2)
    errNo = Err.Number
    Err.Clear
    On Error GoTo 0

    src(0) = 10
    src(1) = 20
    vArr = src

    Probe = "8|" & TypeName(a) & ":" & a(0) & "," & a(1) & "|" & _
        TypeName(a2) & ":" & a2(0) & "," & a2(1) & "|" & _
        "E" & CStr(errNo) & "|" & _
        TypeName(vArr) & ":" & CStr(vArr(0)) & "," & CStr(vArr(1))
End Function
