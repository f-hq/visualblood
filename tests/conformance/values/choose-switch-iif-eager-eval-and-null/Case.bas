Attribute VB_Name = "Case"
Option Explicit

Private mHits As Long

Private Function Bump(ByVal tag As String) As String
    mHits = mHits + 1
    Bump = tag & mHits
End Function

Public Function Probe() As String
    mHits = 0
    Dim r1 As String: r1 = IIf(True, Bump("T"), Bump("F"))
    Dim h1 As Long: h1 = mHits
    mHits = 0
    Dim r2 As Variant: r2 = Switch(False, Bump("A"), True, Bump("B"), True, Bump("C"))
    Dim h2 As Long: h2 = mHits
    Dim r3 As Variant: r3 = Switch(False, 1, False, 2)
    Dim c1 As Variant: c1 = Choose(2, "x", "y", "z")
    Dim c2 As Variant: c2 = Choose(0, "x", "y")
    Dim c3 As Variant: c3 = Choose(5, "x", "y")
    Dim c4 As Variant: c4 = Choose(1.6, "x", "y", "z")
    Dim c5 As Variant, eNull As Long
    On Error Resume Next
    Err.Clear
    c5 = Choose(Null, "x", "y")
    eNull = Err.Number
    Probe = "8|" & r1 & "," & h1 & "|" & r2 & "," & h2 & "|" & IsNull(r3) & "|" & c1 & "," & IsNull(c2) & "," & IsNull(c3) & "," & c4 & "," & eNull & ":" & IsNull(c5)
End Function
