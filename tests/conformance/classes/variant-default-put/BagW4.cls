VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BagW4"
Option Explicit

Private mVal As String

Public Property Get Item(ByVal k As String) As String
Attribute Item.VB_UserMemId = 0
    Item = k & "=" & mVal
End Property

Public Property Let Item(ByVal k As String, ByVal v As String)
    mVal = k & ":" & v
End Property

Public Function Tag(ByVal s As String) As String
    Tag = "[" & s & "]"
End Function
