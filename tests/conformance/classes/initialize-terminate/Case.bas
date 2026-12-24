Attribute VB_Name = "Case"
Option Explicit

Private Function Make(ByVal n As String) As LifeItem
    Dim made As LifeItem
    Set made = New LifeItem
    made.Name = n
    Set Make = made
End Function

Public Function Probe() As String
    Dim a As LifeItem
    Dim v As Variant
    Dim i As Long
    Dim s As String
    LifeText = ""
    Set a = Make("a")
    Set a = Make("b")
    LifeLog "assigned"
    Set a.Child = Make("c")
    Set a = Nothing
    LifeLog "cleared"
    LifeLog Make("d").Name
    Make "e"
    If Make("f").Name = "f" Then LifeLog "body"
    Set v = Make("g")
    v = 5
    For i = 1 To 2
        Dim t As LifeItem
        Set t = New LifeItem
        t.Name = CStr(i)
    Next
    LifeLog "loop"
    Set t = Nothing
    s = LifeText
    Probe = CStr(VarType(s)) & "|" & s
End Function
