Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As New AutoBox520
    Dim beforeIs As Boolean: beforeIs = (a Is Nothing)
    a.Tag = "first"
    Dim t1 As String: t1 = a.Tag
    Set a = Nothing
    Dim midIs As Boolean: midIs = (a Is Nothing)
    Dim t2 As String: t2 = a.Tag
    a.Tag = "second"
    Dim t3 As String: t3 = a.Tag
    Probe = "8|" & beforeIs & "|" & t1 & "|" & midIs & "|[" & t2 & "]|" & t3
End Function
