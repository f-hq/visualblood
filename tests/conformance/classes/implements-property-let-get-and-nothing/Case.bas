Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim impl As New ImplBox460
    Dim iface As IBox460
    Set iface = impl
    iface.Score = 77
    Dim t1 As Boolean, t2 As Boolean, t3 As Boolean
    t1 = TypeOf iface Is IBox460
    t2 = TypeOf iface Is ImplBox460
    Dim emp As IBox460
    t3 = emp Is Nothing
    Probe = "8|" & iface.Score & "|" & impl.DirectScore & "|" & CStr(t1) & "," & CStr(t2) & "," & CStr(t3)
End Function
