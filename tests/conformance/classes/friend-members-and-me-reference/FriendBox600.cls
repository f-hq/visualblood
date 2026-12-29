Attribute VB_Name = "FriendBox600"
Option Explicit
Private mSecret As Long

Friend Property Get Secret() As Long
    Secret = mSecret
End Property

Friend Property Let Secret(ByVal v As Long)
    mSecret = v
End Property

Friend Function Bump(ByVal d As Long) As Long
    mSecret = mSecret + d
    Bump = mSecret
End Function

Public Function Self() As FriendBox600
    Set Self = Me
End Function
