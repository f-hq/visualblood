Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim o As FailInit560
    Dim en As Long, es As String, ed As String
    On Error Resume Next
    Err.Clear
    Set o = New FailInit560
    en = Err.Number
    es = Err.Source
    ed = Err.Description
    On Error GoTo 0
    Probe = "8|" & (en - vbObjectError) & "|" & es & "|" & ed & "|" & (o Is Nothing)
End Function
