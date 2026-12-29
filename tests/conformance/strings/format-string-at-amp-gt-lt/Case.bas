Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|[" & Format$("ab", "@@@") & "]|[" & Format$("ab", "!@@@") & "]|[" & _
            Format$("ab", "&&&") & "]|[" & Format$("aBc", ">") & "]|[" & Format$("aBc", "<") & "]|[" & _
            Format$("123456", "@@@-@@@") & "]"
End Function
