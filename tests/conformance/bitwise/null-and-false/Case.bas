Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Variant
    Dim b As Variant
    Dim sa As String
    Dim sb As String
    a = Null And False
    b = Null And True
    If IsNull(a) Then
        sa = "<Null>"
    Else
        sa = CStr(a)
    End If
    If IsNull(b) Then
        sb = "<Null>"
    Else
        sb = CStr(b)
    End If
    Probe = CStr(VarType(sa & "," & sb)) & "|" & sa & "," & sb
End Function
