Attribute VB_Name = "CellBox"
Option Explicit
Private mVal As Variant

Public Property Get Value() As Variant
Attribute Value.VB_UserMemId = 0
    Value = mVal
End Property

Public Property Let Value(ByVal v As Variant)
    mVal = v
End Property
