Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim nums(1 To 2) As Long
    Dim strs(1 To 2) As String
    Dim fstrs(1 To 2) As String * 3
    Dim vars(1 To 2) As Variant
    Dim dyn() As Long
    nums(1) = 7: strs(1) = "hi": fstrs(1) = "ab": vars(1) = 99
    ReDim dyn(1 To 2): dyn(1) = 5
    Erase nums, strs, fstrs, vars, dyn
    Dim eDyn As Long
    On Error Resume Next
    Dim u As Long: u = UBound(dyn)
    eDyn = Err.Number
    Err.Clear
    On Error GoTo 0
    Probe = "8|" & nums(1) & "|[" & strs(1) & "]|[" & fstrs(1) & "]:" & Len(fstrs(1)) & "|" & IsEmpty(vars(1)) & "|dyn=" & eDyn
End Function
