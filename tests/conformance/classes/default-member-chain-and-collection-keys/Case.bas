Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim col As New Collection
    Dim a As New ValBox460, b As New ValBox460, c As New ValBox460
    a.Val = "first": b.Val = "second": c.Val = "mid"
    col.Add a, "Alpha"
    col.Add b, "Beta"
    col.Add c, "Gamma", Before:=2
    Dim dupErr As Long
    On Error Resume Next
    col.Add a, "alpha"
    dupErr = Err.Number
    Err.Clear
    On Error GoTo 0
    Probe = "8|" & CStr(col(1)) & "," & CStr(col(2)) & "," & CStr(col(3)) & "|" & CStr(col("BETA")) & "|dup=" & dupErr
End Function
