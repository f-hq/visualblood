Attribute VB_Name = "CBox560"
Option Explicit
Implements IBox560
Private mVal As Long
Private Property Get IBox560_Val() As Long
    IBox560_Val = mVal
End Property
Private Property Let IBox560_Val(ByVal v As Long)
    mVal = v * 2
End Property
Private Sub IBox560_Bump(ByRef x As Long)
    x = x + mVal
End Sub
Public Property Get Val() As Long
    Val = mVal + 1
End Property
