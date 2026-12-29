Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b As Byte: b = 255
    Dim i As Integer: i = -1
    Dim l As Long: l = -1&
    Dim ll As LongLong: ll = -1^
    Dim h As String: h = Hex(b) & "," & Hex(i) & "," & Hex(l) & "," & Hex(ll) & "," & Hex(Empty) & "," & IsNull(Hex(Null))
    Dim o As String: o = Oct(b) & "," & Oct(i) & "," & Oct(l) & "," & Oct(ll) & "," & Oct(Empty) & "," & IsNull(Oct(Null))
    Dim fl As String: fl = Hex(15.6) & "," & Oct(7.6)
    Probe = "8|" & h & "|" & o & "|" & fl
End Function
