Attribute VB_Name = "Case"
Option Explicit

Private Function CheckOpt(Optional v As Variant, Optional n As Long, Optional d As Variant = 7) As String
    CheckOpt = IsMissing(v) & "," & IsMissing(n) & "," & IsMissing(d) & ":" & d
End Function

Public Function Probe() As String
    Dim a As String: a = CheckOpt()
    Dim b As String: b = CheckOpt(Empty, 0, 9)
    Dim c As String: c = CheckOpt(, 5)
    Probe = "8|" & a & "|" & b & "|" & c
End Function
