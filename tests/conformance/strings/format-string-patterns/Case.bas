Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s1 As String, s2 As String, s3 As String, s4 As String
    Dim s5 As String, s6 As String, s7 As String, s8 As String
    s1 = Format$("ab", "@@@")
    s2 = Format$("ab", "!@@@")
    s3 = Format$("1234", "@@-@@")
    s4 = Format$("123", "@@-@@")
    s5 = Format$("123456", "@@-@@")
    s6 = Format$("123456", "!@@-@@")
    s7 = Format$("ab", "&&&") & "|" & Format$("ab", "!>-@@@")
    s8 = Format$("", "@;(none)") & "|" & Format$("hi", "@;(none)")
    Probe = "8|[" & s1 & "]|[" & s2 & "]|[" & s3 & "]|[" & s4 & "]|[" & s5 & "]|[" & s6 & "]|" & s7 & "|" & s8
End Function
