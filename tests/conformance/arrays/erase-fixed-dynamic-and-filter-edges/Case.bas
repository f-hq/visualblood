Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim fn(1 To 3) As Long
    fn(1) = 7: fn(2) = 8: fn(3) = 9
    Erase fn
    Dim fs(2 To 3) As String
    fs(2) = "a": fs(3) = "b"
    Erase fs
    Dim dyn() As Long
    ReDim dyn(1 To 2): dyn(1) = 5
    Erase dyn
    On Error Resume Next
    Dim lb As Long: lb = LBound(dyn)
    Dim eDyn As Long: eDyn = Err.Number: Err.Clear
    On Error GoTo 0
    Dim src(0 To 3) As String
    src(0) = "Apple": src(1) = "banana": src(2) = "Apricot": src(3) = "cherry"
    Dim f1 As Variant: f1 = Filter(src, "ap", True, vbTextCompare)
    Dim f2 As Variant: f2 = Filter(src, "ap", False, vbTextCompare)
    Dim f3 As Variant: f3 = Filter(src, "zzz", True, vbTextCompare)
    Probe = "8|fn=" & LBound(fn) & ".." & UBound(fn) & ":" & fn(1) & "," & fn(3) & "|fs=[" & fs(2) & "]|edyn=" & eDyn & "|f1=" & Join(f1, ",") & "|f2=" & Join(f2, ",") & "|f3=" & LBound(f3) & ".." & UBound(f3)
End Function
