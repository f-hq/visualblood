Attribute VB_Name = "Case"
Option Explicit

Private Function MakeWords() As String()
    Dim a(1 To 2) As String
    a(1) = "foo": a(2) = "bar"
    MakeWords = a
End Function

Public Function Probe() As String
    Dim o As New ArrProp520
    o.Init 10, 20, 30
    Dim got() As Long
    got = o.Data
    Dim v As Variant
    v = o.Data
    Dim w() As String
    w = MakeWords()
    Probe = "8|" & LBound(got) & ":" & UBound(got) & ":" & got(2) & "|" & v(3) & "|" & w(1) & "-" & w(2)
End Function
