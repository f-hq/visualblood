Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & VarType(StrComp("a", "b")) & "," & StrComp("a", "A", 0) & "," & StrComp("a", "A", 1) & "," & StrComp("b", "a") & "," & IsNull(StrComp(Null, "a"))
End Function
