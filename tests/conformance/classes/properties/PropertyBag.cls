VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PropertyBag"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Label As String
Private mSize As Long
Private mItems(1 To 3) As Long
Private mPartner As PropertyBag
Private mCalls As Long

Public Property Get Size() As Long
    Size = mSize
End Property

Public Property Let Size(ByVal n As Long)
    mCalls = mCalls + 1
    If n > 100 Then Exit Property
    mSize = n
End Property

Public Property Get Item(ByVal i As Long) As Long
    Item = mItems(i)
End Property

Public Property Let Item(ByVal i As Long, ByVal n As Long)
    mItems(i) = n
End Property

Public Property Get Partner() As PropertyBag
    Set Partner = mPartner
End Property

Public Property Set Partner(ByVal other As PropertyBag)
    Set mPartner = other
End Property

Public Property Get Calls() As Long
    Calls = mCalls
End Property

Public Property Get Sum() As Long
    Dim i As Long
    For i = LBound(mItems) To UBound(mItems)
        Sum = Sum + Item(i)
    Next
    Size = 500
    Sum = Sum + Size
End Property
