Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    On Error Resume Next
    Err.Clear
    Err.Raise 11
    Dim r1 As String: r1 = Err.Number & ":" & Err.Description
    Err.Clear
    Err.Raise 9999, "Src600", "Desc600", "help.chm", 42
    Dim r2 As String: r2 = Err.Number & "|" & Err.Source & "|" & Err.Description & "|" & Err.HelpFile & "|" & Err.HelpContext
    Err.Clear
    Dim r3 As String: r3 = Err.Number & "|" & Len(Err.Source) & "|" & Len(Err.Description) & "|" & Len(Err.HelpFile) & "|" & Err.HelpContext
    On Error GoTo 0
    Probe = "8|" & r1 & "||" & r2 & "||" & r3
End Function
