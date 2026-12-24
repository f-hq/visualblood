Attribute VB_Name = "Case"
Option Explicit

Private Function Made(ByVal n As String) As HeldItem
    Set Made = New HeldItem
    Made.Name = n
End Function

Public Function Probe() As String
    Dim c As New Collection
    Dim item As HeldItem
    HeldLog = ""
    Set item = Made("a")
    c.Add item
    c.Add Made("b"), "b"
    c.Add Made("c")
    c(1).Name = "A"
    HeldLog = HeldLog & item.Name & CStr(c(1) Is item) & " "
    Set item = Nothing
    c.Remove "b"
    HeldLog = HeldLog & "kept" & CStr(c.Count) & " "
    c.Add Nothing
    HeldLog = HeldLog & TypeName(c(3)) & TypeName(c(2)) & " "
    Set c = Nothing
    Dim s As String
    s = HeldLog
    Probe = CStr(VarType(s)) & "|" & s
End Function
