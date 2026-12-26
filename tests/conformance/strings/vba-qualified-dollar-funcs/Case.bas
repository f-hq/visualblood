Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & VBA.Mid$("hello", 2, 3) & "|" & VBA.Left$("abcd", 2) & "|" & VBA.Right$("abcd", 2) & "|" & VBA.Trim$("  hi  ")
End Function
