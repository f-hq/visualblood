VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CbnBox480"
Option Explicit
Private mLabel As String
Private mChild As CbnBox480
Private mCells(1 To 3) As String

Public Property Get Label() As String
    Label = mLabel
End Property
Public Property Let Label(ByVal v As String)
    mLabel = v
End Property
Public Property Get Child() As CbnBox480
    Set Child = mChild
End Property
Public Property Set Child(ByVal o As CbnBox480)
    Set mChild = o
End Property
Public Property Get Cell(ByVal i As Long) As String
    Cell = mCells(i)
End Property
Public Property Let Cell(ByVal i As Long, ByVal v As String)
    mCells(i) = v
End Property
Public Function Describe(ByVal sfx As String) As String
    Describe = mLabel & "/" & mChild.Label & sfx
End Function
