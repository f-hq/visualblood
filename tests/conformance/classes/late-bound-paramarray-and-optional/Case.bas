Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim o As Object
    Set o = New LateOps460
    Dim s1 As String, s2 As String, s3 As String
    s1 = o.OptTest()
    s2 = o.OptTest("hi", 9)
    s3 = o.JoinAll("-", "a", "b", "c")
    Probe = "8|" & s1 & "|" & s2 & "|" & s3
End Function
