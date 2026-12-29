Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim o As New FriendBox600
    o.Secret = 41
    Dim same As Boolean: same = (o.Self Is o)
    Probe = "8|" & o.Secret & "|" & o.Bump(1) & "|" & same
End Function
