Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim h As New HolderW4, b As New BagW4
    Dim t As String
    t = b.Tag("ok")

    Set h.LastValue = b
    h.LastValue("id") = "42"
    Dim got As String
    got = h.LastValue("id")

    h.LastValue = "plain"
    Probe = "8|" & t & "|" & got & "|" & CStr(h.LastValue)
End Function
