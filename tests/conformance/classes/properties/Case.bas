Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As PropertyBag
    Dim s As String
    Set a = New PropertyBag
    a.Size = 5
    a.Size = a.Size + 2.5
    a.Item(2) = 20
    a.Item(3) = a.Item(2) + 1
    Set a.Partner = New PropertyBag
    a.Partner.Size = 9
    a.Partner.Item(1) = 4
    a.Label = "x"
    a.Label = a.Label & "y"
    s = CStr(a.Size) & " " & CStr(a.Item(2)) & CStr(a.Item(3)) & " " & CStr(a.Partner.Size) & CStr(a.Partner.Item(1)) & " "
    s = s & a.Label & " " & CStr(a.Calls) & " " & CStr(a.Partner.Partner Is Nothing) & " " & CStr(a.Sum)
    Probe = CStr(VarType(s)) & "|" & s
End Function
