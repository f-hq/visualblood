VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ImplBox460"
Option Explicit
Implements IBox460

Private mScore As Long

Private Property Get IBox460_Score() As Long
    IBox460_Score = mScore
End Property

Private Property Let IBox460_Score(ByVal v As Long)
    mScore = v
End Property

Public Property Get DirectScore() As Long
    DirectScore = mScore
End Property
