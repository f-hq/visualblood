Attribute VB_Name = "Case"
Option Explicit

Private Function Show(ByVal v As Variant) As String
    Show = CStr(VarType(v)) & ":" & CStr(v)
End Function

Public Function Probe() As String
    Dim a As Byte: a = 5
    Dim b As Byte: b = 3
    Dim r1 As String
    r1 = Show(Not CByte(0)) & "," & Show(Not a) & "," & Show(a And b) & "," & Show(a Or CByte(2)) & "," & Show(a Xor b)
    Dim r2 As String
    r2 = Show(Not True) & "," & Show(True And True) & "," & Show(True And 2) & "," & Show(True Or 2) & "," & Show(True Xor False)
    Probe = "8|" & r1 & "|" & r2
End Function
