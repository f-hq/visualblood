Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c As Currency
    Dim lit As Currency
    lit = 2.5@
    Probe = "8|" & VarType(c) & "," & TypeName(c) & "," & CStr(CCur(1.23455)) & "," & CStr(CCur(1.23465)) & "," & CStr(CCur("1.2345")) & "," & CStr(CCur(1.2)) & "," & CStr(CCur(0)) & "," & CStr(CCur(100)) & "," & CStr(lit)
End Function
