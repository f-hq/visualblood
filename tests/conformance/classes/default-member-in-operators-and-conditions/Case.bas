Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim o As New DefNum600
    o.Inner = 10
    Dim cond As Boolean
    If o Then cond = True
    Dim sc As String
    Select Case o
        Case 10: sc = "ten"
        Case Else: sc = "other"
    End Select
    Probe = "8|" & (o + 5) & "|" & (o & "!") & "|" & (o = 10) & "|" & cond & "|" & sc & "|" & CStr(o) & "|" & CLng(o)
End Function
