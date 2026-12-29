Attribute VB_Name = "Case"
Option Explicit

Private Sub MutateLong(ByRef x As Long)
    x = x + 10
End Sub

Private Function InspectVar(ByRef v As Variant) As String
    InspectVar = VarType(v) & ":" & TypeName(v)
    If VarType(v) = vbLong Then v = v + 1
End Function

Public Function Probe() As String
    Dim n As Long: n = 5
    MutateLong (n)
    Dim afterParens As Long: afterParens = n
    MutateLong n
    Dim afterRef As Long: afterRef = n
    Dim v As Variant: v = 40&
    Dim s1 As String: s1 = InspectVar(v)
    Dim s2 As String: s2 = InspectVar((v))
    Dim s3 As String: s3 = InspectVar(Empty)
    Dim s4 As String: s4 = InspectVar(Null)
    Probe = "8|" & afterParens & "," & afterRef & "|" & s1 & "," & v & "|" & s2 & "," & v & "|" & s3 & "|" & s4
End Function
