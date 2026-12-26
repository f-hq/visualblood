Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim dd As Variant
    Dim dt As Variant
    Dim errNo As Long
    dd = DateDiff("s", #1/1/100#, #12/31/9999#)
    On Error Resume Next
    dt = #1/1/2024# - 1E+10
    errNo = Err.Number
    Err.Clear
    On Error GoTo 0
    Probe = "8|" & TypeName(dd) & ":" & CStr(dd) & ",err:" & CStr(errNo)
End Function
