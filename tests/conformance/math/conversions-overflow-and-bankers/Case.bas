Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b1 As Byte, i1 As Integer, i2 As Integer, l1 As Long, l2 As Long
    b1 = CByte(255.4)
    i1 = CInt(32767.4)
    i2 = CInt(-32768.5)
    l1 = CLng("&HFF")
    l2 = CLng("&O10")
    Dim e1 As Long, e2 As Long, e3 As Long, e4 As Long
    Dim tmp As Variant
    On Error Resume Next
    Err.Clear: tmp = CByte(255.5): e1 = Err.Number
    Err.Clear: tmp = CByte(-0.6): e2 = Err.Number
    Err.Clear: tmp = CInt(32767.5): e3 = Err.Number
    Err.Clear: tmp = CInt(-32768.6): e4 = Err.Number
    On Error GoTo 0
    Probe = "8|" & b1 & "," & i1 & "," & i2 & "," & l1 & "," & l2 & "|E" & e1 & ",E" & e2 & ",E" & e3 & ",E" & e4
End Function
