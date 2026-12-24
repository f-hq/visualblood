Attribute VB_Name = "Case"
Option Explicit

Private Sub Change(n As Long)
    n = n + 100
End Sub

Private Sub Replace(item As FieldItem, ByVal copy As FieldItem)
    copy.Num = 50
    Set copy = Nothing
    Set item = New FieldItem
    item.Num = 60
End Sub

Public Function Probe() As String
    Dim a As FieldItem
    Dim b As FieldItem
    Dim list(1 To 2) As FieldItem
    Dim s As String
    Set a = New FieldItem
    Set b = New FieldItem
    a.Num = 1
    Change a.Num
    s = CStr(a.Num) & " " & CStr(a.ChangeOwn()) & " " & a.Fill(3) & " "
    Set list(1) = a
    Set list(2) = b
    list(2).Num = 7
    Replace list(1), list(2)
    s = s & CStr(a.Num) & " " & CStr(list(1).Num) & " " & CStr(b.Num) & " " & CStr(list(2) Is b)
    Probe = CStr(VarType(s)) & "|" & s
End Function
