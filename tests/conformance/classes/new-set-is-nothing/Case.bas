Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As IdentityItem
    Dim b As IdentityItem
    Dim o As Object
    Dim v As Variant
    Dim s As String
    s = CStr(a Is Nothing) & " "
    Set a = New IdentityItem
    Set b = New IdentityItem
    a.Num = 1
    Set o = a
    Set v = a
    v.Num = v.Num + 6
    s = s & CStr(a Is o) & " " & CStr(a Is b) & " " & CStr(o Is Nothing) & " " & CStr(a.Num) & " " & CStr(b.Num) & " "
    s = s & CStr(a.Self Is a) & " " & CStr(TypeOf o Is IdentityItem) & " " & TypeName(a) & " " & CStr(VarType(a)) & " "
    Set a = Nothing
    s = s & TypeName(a) & " " & CStr(VarType(a)) & " " & CStr(IsObject(a)) & " " & CStr(IsEmpty(a)) & " " & CStr(o.Num)
    Probe = CStr(VarType(s)) & "|" & s
End Function
