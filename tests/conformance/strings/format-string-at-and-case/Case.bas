Attribute VB_Name = "Case"
Option Explicit
Public Function Probe() As String
    Probe = "8|" & Format$("aBc", ">") & "|" & Format$("aBc", "<") & "|" & _
            Format$("1234", "@@-@@") & "|[" & Format$("ab", "@@@@") & "]|[" & _
            Format$("ab", "!@@@@") & "]|" & Format$("", "@@;empty")
End Function
