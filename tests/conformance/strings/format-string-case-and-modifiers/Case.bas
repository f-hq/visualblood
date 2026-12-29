Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String
    a = Format("ab", ">[&]") & "|" & Format("AB", "<[&]") & "|" & Format("a", "!@-@") & "|" & Format("a", "@-@")
    b = Format("abc", "&-&") & "|" & Format("abc", "!&-&") & "|" & Format("ab", "@@@") & "|" & Format("ab", "&&&")
    Probe = "8|" & a & "||" & b
End Function
