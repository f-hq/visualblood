Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String
    a = InStr(1, "abc", "") & "," & InStr(3, "abc", "") & "," & InStr(4, "abc", "") & "," & InStr(1, "", "")
    Dim b As String
    b = InStrRev("abc", "", -1) & "," & InStrRev("abc", "", 2) & "," & InStrRev("abc", "", 10) & "," & InStrRev("", "", -1)
    Dim c As String
    c = InStr(1, "AbC", "b", vbBinaryCompare) & "," & InStr(1, "AbC", "b", vbTextCompare) & "," & InStrRev("aBaB", "b", -1, vbBinaryCompare) & "," & InStrRev("aBaB", "b", -1, vbTextCompare)
    Dim d As String, r1 As Variant, r2 As Variant, e1 As Long, e2 As Long
    On Error Resume Next
    Err.Clear: r1 = InStrRev(Null, "a"): e1 = Err.Number
    Err.Clear: r2 = InStrRev("a", Null): e2 = Err.Number
    On Error GoTo 0
    d = IsNull(InStr(Null, "a")) & "," & IsNull(InStr("a", Null)) & "," & e1 & ":" & IsNull(r1) & "," & e2 & ":" & IsNull(r2)
    Probe = "8|" & a & "|" & b & "|" & c & "|" & d
End Function
