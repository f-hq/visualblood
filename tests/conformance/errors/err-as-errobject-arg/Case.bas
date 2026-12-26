Attribute VB_Name = "Case"
Option Explicit

Private Function ReadErrInfo(ByVal e As ErrObject) As String
    ReadErrInfo = e.Number & ":" & e.Description
End Function

Public Function Probe() As String
    On Error Resume Next
    Err.Raise 1005, "src", "boom"
    Dim e As ErrObject
    Set e = Err
    Probe = "8|" & ReadErrInfo(Err) & "|" & e.Number & ":" & e.Source
    Err.Clear
End Function
