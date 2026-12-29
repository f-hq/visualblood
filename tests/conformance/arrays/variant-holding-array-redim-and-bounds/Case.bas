Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim v As Variant
    v = Array(10, 20, 30)
    Dim a() As Long
    Dim eUnalloc As Long
    On Error Resume Next
    Err.Clear: Dim x As Long: x = LBound(a): eUnalloc = Err.Number
    On Error GoTo 0
    Dim eEmpty As Boolean: eEmpty = IsArray(Empty)
    Dim eSplit As String
    Dim sp As Variant: sp = Split("")
    eSplit = IsArray(sp) & ":" & LBound(sp) & ".." & UBound(sp)
    Probe = "8|" & IsArray(v) & ":" & LBound(v) & ".." & UBound(v) & "|E" & eUnalloc & "|" & eEmpty & "|" & eSplit
End Function
