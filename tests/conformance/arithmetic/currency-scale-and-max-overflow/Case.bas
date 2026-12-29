Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Currency, b As Currency, c As Currency, mx As Currency
    Dim e1 As Long
    a = CCur("100.1234")
    b = CCur("2.5")
    c = a * b
    mx = CCur("922337203685477.5807")
    On Error Resume Next
    Dim ov As Currency
    ov = mx + CCur("0.0001")
    e1 = Err.Number
    Err.Clear
    On Error GoTo 0
    Probe = "8|" & CStr(c) & "|" & CStr(a + b) & "|" & CStr(a - b) & "|" & CStr(mx) & "|e=" & e1
End Function
