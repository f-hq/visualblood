VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ArrProp520"
Option Explicit
Private mArr(1 To 3) As Long

Public Sub Init(ByVal a As Long, ByVal b As Long, ByVal c As Long)
    mArr(1) = a: mArr(2) = b: mArr(3) = c
End Sub

Public Property Get Data() As Long()
    Data = mArr
End Property
