Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim h As New PropHolder400
    h.Slot(2) = 35
    h.Slot(1) = h.Slot(2) + 5
    h.Child = 99
    Probe = "8|" & h.Slot(1) & "," & h.Slot(2) & "|" & h.Child.Val & "|" & h.Child
End Function
