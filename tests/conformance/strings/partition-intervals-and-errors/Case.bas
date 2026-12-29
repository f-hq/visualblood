Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r1 As String: r1 = "[" & Partition(0, 1, 10, 5) & "]"
    Dim r2 As String: r2 = "[" & Partition(1, 1, 10, 5) & "]"
    Dim r3 As String: r3 = "[" & Partition(5, 1, 10, 5) & "]"
    Dim r4 As String: r4 = "[" & Partition(6, 1, 10, 5) & "]"
    Dim r5 As String: r5 = "[" & Partition(11, 1, 10, 5) & "]"
    Dim r6 As String: r6 = "[" & Partition(5, 1, 10, 1) & "]"
    Dim e1 As Long, e2 As Long, tmp As String
    On Error Resume Next
    Err.Clear
    tmp = Partition(5, 1, 10, 0)
    e1 = Err.Number
    Err.Clear
    tmp = Partition(5, 10, 5, 1)
    e2 = Err.Number
    Probe = "8|" & r1 & "|" & r2 & "|" & r3 & "|" & r4 & "|" & r5 & "|" & r6 & "|" & e1 & "," & e2
End Function
