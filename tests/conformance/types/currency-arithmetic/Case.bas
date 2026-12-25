Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c1 As Currency, c2 As Currency
    c1 = CCur(1.25): c2 = CCur(2.5)
    Dim eq As Boolean
    eq = (CCur(1.2345) = 1.2345)
    Probe = "8|" & VarType(c1 + c2) & ":" & CStr(c1 + c2) & "," & VarType(c1 * c2) & ":" & CStr(c1 * c2) & "," & VarType(c1 / c2) & ":" & CStr(c1 / c2) & "," & VarType(c1 * 2%) & ":" & CStr(c1 * 2%) & "," & CStr(eq) & "," & CStr(-c1)
End Function
