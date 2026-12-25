Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & VarType(Hex(10)) & "," & Hex(0) & "," & Hex(255) & "," & Hex(CByte(15)) & "," & Hex(-1) & "," & Hex(-1&) & "," & Hex(-1^) & "," & Hex(16.6) & "," & Hex(Empty) & "," & IsNull(Hex(Null)) & "," & VarType(Hex$(10))
End Function
