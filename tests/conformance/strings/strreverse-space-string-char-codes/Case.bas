Attribute VB_Name = "Case"
Option Explicit

Private Function TryOp(ByVal m As Long) As String
    On Error Resume Next
    Err.Clear
    Dim r As Variant
    Select Case m
        Case 1: r = String(3, Null)
        Case 2: r = Space(Null)
        Case 3: r = String(-1, "a")
        Case 4: r = Space(-1)
    End Select
    If Err.Number <> 0 Then
        TryOp = "E" & Err.Number
    ElseIf IsNull(r) Then
        TryOp = "NULL"
    Else
        TryOp = "[" & CStr(r) & "]"
    End If
End Function

Public Function Probe() As String
    Dim u As String: u = ChrW$(&H3B1) & ChrW$(&H3B2) & ChrW$(&H3B3)
    Dim rev As String: rev = StrReverse(u)
    Dim rcodes As String: rcodes = AscW(Mid$(rev, 1, 1)) & "," & AscW(Mid$(rev, 2, 1)) & "," & AscW(Mid$(rev, 3, 1))
    Dim a As String, b As String
    a = rcodes & "|" & String(3, "xyz") & "|" & String(3, 65) & "|" & String(3, 321) & "|" & Len(String(0, "a")) & "|" & Len(Space(0)) & "|" & Len(Space(4))
    b = TryOp(1) & "|" & TryOp(2) & "|" & TryOp(3) & "|" & TryOp(4)
    Probe = "8|" & a & "||" & b
End Function
