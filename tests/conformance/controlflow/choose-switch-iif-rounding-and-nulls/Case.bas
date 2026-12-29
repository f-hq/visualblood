Attribute VB_Name = "Case"
Option Explicit

Private Function FmtV(ByVal v As Variant) As String
    If IsNull(v) Then FmtV = "NULL" Else FmtV = CStr(v)
End Function

Private Function TryCase(ByVal m As Long) As String
    On Error Resume Next
    Err.Clear
    Dim r As Variant
    Select Case m
        Case 1: r = Choose(0, "a", "b")
        Case 2: r = Choose(3, "a", "b")
        Case 3: r = Choose(1.5, "a", "b", "c")
        Case 4: r = Choose(2.5, "a", "b", "c")
        Case 5: r = Choose(Null, "a", "b")
        Case 6: r = Switch(False, 1, True, 2, True, 3)
        Case 7: r = Switch(False, 1, Null, 2)
        Case 8: r = IIf(Null, "t", "f")
        Case 9: r = IIf(Empty, "t", "f")
    End Select
    If Err.Number <> 0 Then TryCase = "E" & Err.Number Else TryCase = FmtV(r)
End Function

Public Function Probe() As String
    Probe = "8|" & TryCase(1) & "|" & TryCase(2) & "|" & TryCase(3) & "|" & TryCase(4) & "|" & TryCase(5) & "||" & TryCase(6) & "|" & TryCase(7) & "|" & TryCase(8) & "|" & TryCase(9)
End Function
