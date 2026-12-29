Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim euro As String: euro = ChrW$(&H20AC)
    Dim alpha As String: alpha = ChrW$(&H3B1)
    Dim neg1 As String: neg1 = ChrW$(-1)
    Probe = "8|" & AscW(euro) & "|" & AscW(alpha) & "|" & AscW(neg1) & "|" & Asc("A") & "|" & Chr$(66)
End Function
