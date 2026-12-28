VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CIdxProp"
Option Explicit

Private items(1 To 3) As String
Private objs(1 To 2) As Object

Public Property Get Cell(Optional ByVal idx As Long = 1) As String
    Cell = items(idx)
End Property

Public Property Let Cell(Optional ByVal idx As Long = 1, ByVal v As String)
    items(idx) = v
End Property

Public Property Get Slot(ByVal idx As Long) As Object
    Set Slot = objs(idx)
End Property

Public Property Set Slot(ByVal idx As Long, ByVal o As Object)
    Set objs(idx) = o
End Property
