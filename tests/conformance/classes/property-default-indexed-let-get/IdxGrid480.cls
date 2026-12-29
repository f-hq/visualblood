VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "IdxGrid480"
Option Explicit
Private mData(1 To 5) As String

Public Property Get Item(ByVal idx As Long) As String
Attribute Item.VB_UserMemId = 0
    Item = mData(idx)
End Property

Public Property Let Item(ByVal idx As Long, ByVal v As String)
    mData(idx) = v
End Property
