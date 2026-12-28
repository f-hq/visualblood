Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & IndexConvert.RunFromDecl() & "|" & ProgressMeter.TagName()
End Function
