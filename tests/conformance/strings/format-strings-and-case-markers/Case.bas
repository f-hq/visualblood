Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & Format$("aBc", ">") & "|" & Format$("AbC", "<") & "|" & Format$("1234", "@@-@@") & "|" & Format$("12", "@@-@@") & "|" & Format$("12", "!@@-@@") & "|" & Format$("", "@;empty")
End Function
