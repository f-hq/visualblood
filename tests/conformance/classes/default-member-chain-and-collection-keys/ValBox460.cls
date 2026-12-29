VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ValBox460"
Option Explicit

Private mVal As String

Public Property Get Val() As String
Attribute Val.VB_UserMemId = 0
    Val = mVal
End Property

Public Property Let Val(ByVal v As String)
    mVal = v
End Property
