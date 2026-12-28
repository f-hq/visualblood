Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim t As String: t = vbTab & "  AbC  " & vbTab
    Probe = "8|[" & Space$(0) & "][" & Space$(4) & "]|[" & LTrim$("  a  ") & "][" & RTrim$("  a  ") & "][" & Trim$("  a  ") & "]|" & _
        Len(Trim$(t)) & "|" & LCase$("AbC123") & "|" & UCase$("AbC123") & "|" & String$(4, "z")
End Function
