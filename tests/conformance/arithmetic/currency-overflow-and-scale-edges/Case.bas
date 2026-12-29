Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim mx As Currency: mx = CCur("922337203685477.5807")
    Dim mn As Currency: mn = CCur("-922337203685477.5808")
    Dim e1 As Long, e2 As Long
    On Error Resume Next
    Dim t As Currency
    t = mx + CCur("0.0001"): e1 = Err.Number: Err.Clear
    t = -mn: e2 = Err.Number: Err.Clear
    On Error GoTo 0
    Dim i1 As Variant: i1 = Int(CCur("-1.5"))
    Dim f1 As Variant: f1 = Fix(CCur("-1.5"))
    Dim p As Currency: p = CCur("1.25") * 4
    Probe = "8|e=" & e1 & "," & e2 & "|if=" & VarType(i1) & ":" & i1 & "," & VarType(f1) & ":" & f1 & "|p=" & p
End Function
