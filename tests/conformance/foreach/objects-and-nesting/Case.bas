Attribute VB_Name = "Case"
Option Explicit

Private Function Made(ByVal n As Long) As LoopItem
    Set Made = New LoopItem
    Made.N = n
End Function

Public Function Probe() As String
    Dim c As New Collection
    Dim item As LoopItem
    Dim o As Object
    Dim x As Variant
    Dim y As Variant
    Dim s As String
    c.Add Made(1)
    c.Add Made(2)
    c.Add Made(3)
    For Each item In c
        s = s & CStr(item.N)
        item.N = item.N * 2
    Next item
    s = s & CStr(item Is Nothing) & " "
    For Each o In c
        If o.N = 4 Then Exit For
        s = s & CStr(o.N)
    Next
    s = s & CStr(o.N) & " "
    For Each x In c
        For Each y In c
            If y.N = 6 Then Exit For
            s = s & CStr(x.N * y.N) & ","
        Next y
        If x.N = 4 Then Exit For
    Next x
    s = s & CStr(x.N) & CStr(y.N)
    Probe = CStr(VarType(s)) & "|" & s
End Function
