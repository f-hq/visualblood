Attribute VB_Name = "Case"
Option Explicit

Private Function Make(ByVal n As String) As OrderItem
    Set Make = New OrderItem
    Make.Name = n
End Function

Private Sub Locals()
    Dim v As Variant
    Dim item As OrderItem
    Set v = Make("variant")
    Set item = Make("object")
End Sub

Private Sub Elements()
    Dim list(1 To 2) As OrderItem
    Set list(2) = Make("list2")
    Set list(1) = Make("list1")
End Sub

Public Function Probe() As String
    Dim n As Long
    Dim list() As OrderItem
    Dim s As String
    OrderText = ""
    Locals
    OrderLog "|"
    Elements
    OrderLog "|"
    n = Make("x").Add(Make("y").Num)
    OrderLog "|"
    ReDim list(1 To 3)
    Set list(1) = Make("1")
    Set list(3) = Make("3")
    ReDim Preserve list(1 To 2)
    OrderLog "cut"
    ReDim list(1 To 2)
    OrderLog "new"
    s = OrderText
    Probe = CStr(VarType(s)) & "|" & s
End Function
