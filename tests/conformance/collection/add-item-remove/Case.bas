Attribute VB_Name = "Case"
Option Explicit

Private Function Joined(ByVal c As Collection) As String
    Dim i As Long
    For i = 1 To c.Count
        Joined = Joined & CStr(c.Item(i)) & ","
    Next i
    Joined = Joined & " "
End Function

Public Function Probe() As String
    Dim c As New Collection
    Dim o As Object
    Dim x As Long
    Dim s As String
    x = 5
    c.Add x
    x = 6
    c.Add 1.5, "k"
    c.Add "s", , 1
    c.Add 7, , , 1
    s = Joined(c) & CStr(c.Count) & TypeName(c) & " "
    c.Add Key:="n", Item:=8, After:="k"
    c.Add Item:=9, Before:="N"
    s = s & Joined(c)
    c.Remove 1
    c.Remove "K"
    s = s & Joined(c)
    Set o = c
    o.Add 10, "late"
    o.Remove 1
    s = s & CStr(o.Count) & CStr(o.Item("late")) & CStr(o.Item(1)) & CStr(o Is c) & CStr(TypeOf o Is Collection)
    Probe = CStr(VarType(s)) & "|" & s
End Function
