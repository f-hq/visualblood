VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "HolderW4"
Option Explicit

Private mLast As Variant

Public Property Get LastValue() As Variant
    If IsObject(mLast) Then
        Set LastValue = mLast
    Else
        LastValue = mLast
    End If
End Property

Public Property Let LastValue(ByVal v As Variant)
    mLast = v
End Property

Public Property Set LastValue(ByVal v As Variant)
    Set mLast = v
End Property
