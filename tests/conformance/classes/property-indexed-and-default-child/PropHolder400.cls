Attribute VB_Name = "PropHolder400"
Option Explicit

Private mSlots(1 To 3) As Long
Private mChild As PropBox400

Private Sub Class_Initialize()
    Set mChild = New PropBox400
End Sub

Public Property Get Slot(ByVal idx As Long) As Long
    Slot = mSlots(idx)
End Property

Public Property Let Slot(ByVal idx As Long, ByVal v As Long)
    mSlots(idx) = v
End Property

Public Property Get Child() As PropBox400
    Set Child = mChild
End Property
