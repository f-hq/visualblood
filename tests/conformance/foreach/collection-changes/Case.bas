Attribute VB_Name = "Case"
Option Explicit

Private Function Three() As Collection
    Set Three = New Collection
    Three.Add 10
    Three.Add 20
    Three.Add 30
End Function

Public Function Probe() As String
    Dim c As Collection
    Dim x As Variant
    Dim s As String
    Set c = Three()
    For Each x In c
        s = s & CStr(x) & ","
        If x = 10 Then c.Remove 2
        If x = 30 Then c.Add 40
    Next x
    s = s & CStr(c.Count) & " "
    Set c = Three()
    For Each x In c
        s = s & CStr(x) & ","
        c.Remove 1
    Next x
    s = s & CStr(c.Count) & " "
    Set c = Three()
    For Each x In c
        s = s & CStr(x) & ","
        If x = 20 Then c.Add 25, , 3
        If x = 20 Then c.Add 5, , 1
        If c.Count < 9 And x = 10 Then c.Add 50
    Next x
    s = s & CStr(c.Count) & " "
    Set c = Three()
    For Each x In c
        s = s & CStr(x) & ","
        If x = 20 Then Set c = Nothing
    Next x
    s = s & CStr(c Is Nothing) & TypeName(x) & " "
    For Each x In Three()
        s = s & CStr(x)
    Next
    Probe = CStr(VarType(s)) & "|" & s
End Function
