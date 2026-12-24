Attribute VB_Name = "Case"
Option Explicit

Private Function AddOne(ByVal n As Long) As Long
    AddOne = n + 1
End Function

Private Function Kind(n As Variant) As String
    Kind = TypeName(n)
End Function

Public Function Probe() As String
    Dim a As New PriceCell
    Dim b As New PriceCell
    Dim o As Object
    Dim v As Variant
    Dim s As String
    a.Name = "a"
    b.Name = "b"
    a = 5
    b = 7
    s = CStr(a + b) & a & CStr(a < b) & CStr(-a) & CStr(AddOne(a)) & Kind(a) & CStr(VarType(a)) & " "
    v = a
    s = s & TypeName(v) & " "
    Set v = a
    v = 3
    s = s & TypeName(v) & CStr(a.Value) & " "
    Set o = a
    o = 6
    s = s & CStr(o + 1) & CStr(a) & " "
    a = b
    s = s & CStr(a) & CStr(a Is b) & " "
    Select Case b
        Case 6: s = s & "six"
        Case 7: s = s & "seven"
    End Select
    PriceLog = ""
    If a = b Then s = s & " " & PriceLog
    a = b
    s = s & PriceLog
    Probe = CStr(VarType(s)) & "|" & s
End Function
