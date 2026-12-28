Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim h As New ArrHolder
    Dim a() As Long
    a = h.Items
    Dim ns() As String
    ns = h.MakeNames
    a(2) = 99
    Dim b() As Long
    b = h.Items
    Probe = "8|" & CStr(a(1)) & "," & CStr(a(2)) & "," & CStr(a(3)) & "|" & CStr(b(2)) & "|" & ns(0) & "-" & ns(1)
End Function
