Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As LongLong: a = CLngLng(1099511627776^) ' 2^40
    Dim b As LongLong: b = -a
    Dim p As LongPtr: p = a + 7
    Dim h As String: h = Hex$(CLngLng(&H12345678&) * CLngLng(16))
    Dim q As LongLong: q = CLngLng(100000000000^) \ CLngLng(3)
    Dim eOv As Long
    On Error Resume Next
    Err.Clear
    Dim ov As LongLong: ov = CLngLng("9223372036854775807") + 1
    eOv = Err.Number
    On Error GoTo 0
    Probe = "8|" & VarType(a) & "," & VarType(p) & "|" & CStr(a) & "|" & CStr(b) & "|" & CStr(p) & "|" & h & "|" & CStr(q) & "|ov=" & eOv
End Function
