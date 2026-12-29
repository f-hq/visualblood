Attribute VB_Name = "DefNum600"
Option Explicit
Public Inner As Long

Public Property Get Val() As Long
Attribute Val.VB_UserMemId = 0
    Val = Inner
End Property
