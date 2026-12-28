Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c1 As Currency, c2 As Currency, cMax As Currency
    c1 = CCur("0.0003")
    c2 = CCur("0.0004")
    Dim p As Currency
    p = c1 * c2
    Dim q As Variant
    q = CCur("1.5") / CCur("0.5")
    cMax = CCur("922337203685477.5807")
    Dim eOv As Long
    On Error Resume Next
    Dim boom As Currency
    boom = cMax + CCur("0.0001")
    eOv = Err.Number
    On Error GoTo 0
    Dim dEq As Boolean
    dEq = (CDec("12.3456") = CCur("12.3456"))
    Probe = "8|" & CStr(p) & "|" & VarType(q) & ":" & CStr(q) & "|" & CStr(cMax) & "|E" & eOv & "|" & CStr(dEq)
End Function
