Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim nb As String: nb = ChrW$(160) & "a" & ChrW$(160)
    Dim tb As String: tb = vbTab & "a" & vbTab
    Dim a As String, b As String
    a = IsNull(Trim(Null)) & "|" & IsNull(LTrim(Null)) & "|" & IsNull(RTrim(Null))
    b = Len(Trim(nb)) & "|" & Len(Trim(tb)) & "|[" & Trim("  a  ") & "]|[" & LTrim("  a  ") & "]|[" & RTrim("  a  ") & "]"
    Probe = "8|" & a & "||" & b
End Function
