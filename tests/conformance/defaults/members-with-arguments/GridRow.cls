VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GridRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mCells(1 To 3) As Long

Public Property Get Cell(ByVal i As Long) As Long
Attribute Cell.VB_UserMemId = 0
    Cell = mCells(i)
End Property

Public Property Let Cell(ByVal i As Long, ByVal n As Long)
    mCells(i) = n
End Property
