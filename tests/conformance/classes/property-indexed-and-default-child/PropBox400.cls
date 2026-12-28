Attribute VB_Name = "PropBox400"
Option Explicit

Private mVal As Long

Public Property Get Val() As Long
Attribute Val.VB_UserMemId = 0
    Val = mVal
End Property

Public Property Let Val(ByVal v As Long)
    mVal = v
End Property
