Attribute VB_Name = "IdxBox570"
Option Explicit
Private mItems(1 To 3) As String
Private mTarget As IdxBox570

Public Property Get Item(ByVal idx As Long) As String
Attribute Item.VB_UserMemId = 0
    Item = mItems(idx)
End Property

Public Property Let Item(ByVal idx As Long, ByVal v As String)
    mItems(idx) = v
End Property

Public Property Get Target() As IdxBox570
    Set Target = mTarget
End Property

Public Property Set Target(ByVal o As IdxBox570)
    Set mTarget = o
End Property
