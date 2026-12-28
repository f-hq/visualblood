Attribute VB_Name = "IndexConvert"
Option Explicit
Global ProgressMeter As ProgressDisplay

Public Function RunFromDecl() As String
    Set ProgressMeter = New ProgressDisplay
    RunFromDecl = ProgressMeter.ShowProgressMeter()
End Function
