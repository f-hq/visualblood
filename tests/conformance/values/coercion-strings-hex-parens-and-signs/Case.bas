Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As String
    a = CInt("&H10") & "," & CLng("&O10") & "," & CDbl("  -42.5  ") & "," & CDbl("1e2") & "," & CDbl("1d2")
    Dim b As String, v1 As Variant, v2 As Variant, v3 As Variant, e1 As Long, e2 As Long, e3 As Long
    On Error Resume Next
    Err.Clear: v1 = CDbl("(5)"): e1 = Err.Number
    Err.Clear: v2 = CDbl("5-"): e2 = Err.Number
    Err.Clear: v3 = CCur("$12.50"): e3 = Err.Number
    On Error GoTo 0
    b = v1 & ":" & e1 & "," & v2 & ":" & e2 & "," & v3 & ":" & e3
    Probe = "8|" & a & "|" & b
End Function
