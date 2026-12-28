Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim n1 As Long, n2 As Long, n3 As Long, n4 As Long
    Dim d1 As String, s1 As String
    On Error Resume Next
    Err.Raise 11
    n1 = Err.Number
    Err.Number = 0
    n2 = Err.Number
    Err.Raise 6
    Err = 0
    n3 = Err.Number
    Err.Raise Number:=vbObjectError + 5, Source:="s2", Description:="d2"
    n4 = Err.Number - vbObjectError
    s1 = Err.Source
    d1 = Err.Description
    Err.Source = "s3"
    Err.Description = "d3"
    Probe = "8|" & CStr(n1) & "," & CStr(n2) & "," & CStr(n3) & "|" & CStr(n4) & "," & s1 & "," & d1 & "|" & Err.Source & "," & Err.Description
End Function
