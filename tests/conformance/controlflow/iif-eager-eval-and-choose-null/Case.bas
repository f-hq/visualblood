Attribute VB_Name = "Case"
Option Explicit

Private mHits As Long

Private Function Side(ByVal v As Long) As Long
    mHits = mHits + 1
    Side = v
End Function

Public Function Probe() As String
    mHits = 0
    Dim r1 As Variant: r1 = IIf(True, Side(10), Side(20))
    Dim h1 As Long: h1 = mHits
    Dim r2 As Variant: r2 = IIf(False, Side(30), Side(40))
    Dim h2 As Long: h2 = mHits
    Dim ch As Variant: ch = Choose(2, "a", "b", "c")
    Dim sw As Variant: sw = Switch(1 = 2, "x", 2 = 2, "y", 3 = 3, "z")
    Probe = "8|" & r1 & ":" & h1 & "|" & r2 & ":" & h2 & "|" & ch & "|" & sw
End Function
