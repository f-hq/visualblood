Attribute VB_Name = "Case"
Option Explicit

Private Function Show(ByVal v As Variant) As String
    If IsNull(v) Then
        Show = "N"
    Else
        Show = CStr(VarType(v)) & ":" & CStr(v)
    End If
End Function

Public Function Probe() As String
    Dim s As String
    s = Show(Null And 0) & "," & Show(Null And 5) & "," & Show(Null Or 5) & "," & Show(Null Or -1)
    s = s & "," & Show(Null Or True) & "," & Show(Null Xor 1) & "," & Show(Null Eqv 1)
    s = s & "," & Show(Null Imp -1) & "," & Show(Null Imp 0) & "," & Show(0 Imp Null) & "," & Show(5 Imp Null)
    Probe = CStr(VarType(s)) & "|" & s
End Function
