VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DualSlot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mVal As Variant
Private mKind As String

Public Property Get Kind() As String
    Kind = mKind
End Property

Public Property Get Item() As Variant
    If IsObject(mVal) Then
        Set Item = mVal
    Else
        Item = mVal
    End If
End Property

Public Property Let Item(ByVal v As Variant)
    mKind = "let"
    mVal = v
End Property

Public Property Set Item(ByVal v As Object)
    mKind = "set"
    Set mVal = v
End Property
