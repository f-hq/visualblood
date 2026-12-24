VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SequenceItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mItems(1 To 2) As Long

Public Property Get At(ByVal i As Long) As Long
    At = mItems(i)
End Property

Public Property Let At(ByVal i As Long, ByVal n As Long)
    mItems(i) = n
End Property

Public Function Add(ByVal a As Long, ByVal b As Long) As Long
    Add = a + b
End Function
