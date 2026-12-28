Attribute VB_Name = "Case"
Option Explicit

Private Function Impresi—n1() As String
    Dim —x As Long
    Dim €y As Long
    Dim a§b As Long
    —x = 7
    €y = 8
    a§b = 10
    Impresi—n1 = CStr(—x) & "," & CStr(€y) & "," & CStr(a§b)
End Function

Public Function Probe() As String
    Probe = "8|" & Impresi—n1()
End Function
