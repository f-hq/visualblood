Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As New DualSlot, b As New DualSlot
    b.Item = "inner"
    a.Item = 42
    Dim r1 As String
    r1 = a.Kind & ":" & a.Item
    Set a.Item = b
    Dim r2 As String
    r2 = a.Kind & ":" & CStr(a.Item Is b) & ":" & a.Item.Item
    Set a.Item = Nothing
    Dim r3 As String
    r3 = a.Kind & ":" & CStr(a.Item Is Nothing)
    Probe = "8|" & r1 & "|" & r2 & "|" & r3
End Function
