Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim h As New FriendHelper
    Probe = "8|" & h.Add(3) & "," & h.Add(3, 10) & "," & h.BinVal
End Function
