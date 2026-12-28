Attribute VB_Name = "Case"
Option Explicit

Private calls As String

Private Function Tag(ByVal name As String, ByVal v As Long) As Long
    calls = calls & name & ","
    Tag = v
End Function

Public Function Probe() As String
    Dim r As String
    calls = ""
    Select Case Tag("T", 5)
        Case Tag("A", 1) To Tag("B", 3)
            r = "low"
        Case Tag("C", 4), Tag("D", 5), Tag("E", 6)
            r = "mid"
        Case Tag("F", 7)
            r = "high"
        Case Else
            r = "else"
    End Select
    Dim s As String
    s = r & ":" & calls

    Dim rev As String
    Select Case 3
        Case 5 To 1: rev = "hit"
        Case Else: rev = "miss"
    End Select
    s = s & "|" & rev

    Dim nv As Variant
    nv = Null
    Dim nulRes As String
    Select Case nv
        Case Null: nulRes = "null"
        Case Else: nulRes = "else"
    End Select
    s = s & "|" & nulRes

    Dim sr As String
    Select Case "m"
        Case "a" To "z": sr = "lower"
        Case Else: sr = "other"
    End Select
    s = s & "|" & sr
    Select Case "M"
        Case "a" To "z": sr = "lower"
        Case Else: sr = "other"
    End Select
    s = s & "|" & sr

    Dim isr As String
    Select Case -5
        Case Is < -10: isr = "a"
        Case Is <= -5: isr = "b"
        Case Else: isr = "c"
    End Select
    s = s & "|" & isr

    Probe = s
End Function
