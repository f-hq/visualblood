Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b As Byte
    Dim v As Variant
    Dim e1 As Long, e2 As Long
    On Error Resume Next
    Err.Clear: v = CByte(-1): e1 = Err.Number
    Err.Clear: v = CByte(256): e2 = Err.Number
    On Error GoTo 0
    Probe = "8|" & VarType(b) & "," & TypeName(b) & "," & CByte(2.5) & "," & CByte(3.5) & "," & CByte(False) & "," & CByte(True) & "," & e1 & "," & e2
End Function
