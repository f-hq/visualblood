Attribute VB_Name = "Case"
Option Explicit

Private gVal As Long

Private Sub TouchGlobal(ParamArray p() As Variant)
    gVal = 5
End Sub

Private Sub AliasedByRef(ByRef x As Long, ParamArray p() As Variant)
    x = 7
End Sub

Private Sub AliasedWriteP(ByRef x As Long, ParamArray p() As Variant)
    p(0) = 9
End Sub

Private Function Ret42(ParamArray p() As Variant) As Long
    p(0) = p(0) + 1
    Ret42 = 42
End Function

Private Sub TryBadType(ByRef inErr As Long, ParamArray p() As Variant)
    On Error Resume Next
    p(0) = "not-a-number"
    inErr = Err.Number
    Err.Clear
End Sub

Private Sub WriteThenRaise(ParamArray p() As Variant)
    p(0) = 9
    Err.Raise 5
End Sub

Public Function Probe() As String
    Dim parts(1 To 10) As String
    Dim a As Long, b As Long, inErr As Long, outErr As Long

    gVal = 1: TouchGlobal gVal
    parts(1) = "g=" & gVal

    a = 1: AliasedByRef a, a
    parts(2) = "byref=" & a

    a = 1: AliasedWriteP a, a
    parts(3) = "dup=" & a

    a = 1: a = Ret42(a)
    parts(4) = "ret=" & a

    a = 1: inErr = 0: outErr = 0
    On Error Resume Next
    TryBadType inErr, a
    outErr = Err.Number
    On Error GoTo 0
    parts(5) = "bad=" & inErr & "," & outErr & "," & a

    a = 1: outErr = 0
    On Error Resume Next
    WriteThenRaise a
    outErr = Err.Number
    On Error GoTo 0
    parts(6) = "raise=" & outErr & "," & a

    Dim m As New PaBox
    m.Val = 10
    parts(7) = "me=" & m.CheckMeShadow()

    Dim o As Object: Set o = New PaBox
    a = 2: b = 3
    parts(8) = "late=" & o.SumMut("L", a, b) & "(" & a & "," & b & ")"
    parts(9) = "late0=" & o.SumMut("Z")
    parts(10) = "cbn=" & CallByName(o, "SumMut", VbMethod, "C", 4, 5)

    Probe = "8|" & Join(parts, "|")
End Function
