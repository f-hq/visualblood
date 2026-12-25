Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & VarType(Oct(8)) & ":" & Oct(0) & ":" & Oct(8) & ":" & Oct(255) & ":" & Oct$(CByte(15)) & ":" & Oct(-1) & ":" & Oct(CLng(-1)) & ":" & Oct(Empty) & ":" & IsNull(Oct(Null))
End Function
