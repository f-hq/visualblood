Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String, b As String, c As String, d As String
    a = Format("12345", "@@-@@") & "|" & Format("12345", "!@@-@@")
    b = "[" & Format("ab", "@@@") & "]|[" & Format("ab", "!@@@") & "]|[" & Format("ab", "&&&") & "]|[" & Format("ab", "!&&&") & "]"
    c = Format("abc", ">@@") & "|" & Format("ABC", "<@@") & "|" & Format("hi", ">") & "|" & Format("HI", "<")
    d = Format("", "@;""empty""") & "|" & Format("x", "@;""empty""")
    Probe = "8|" & a & "||" & b & "||" & c & "||" & d
End Function
