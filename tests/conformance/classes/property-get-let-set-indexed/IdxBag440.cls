VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "IdxBag440"
Option Explicit

Private mItems(1 To 2) As Variant
Private mLog As String

Public Property Get Slot(ByVal k As Long) As Variant
    If IsObject(mItems(k)) Then
        Set Slot = mItems(k)
    Else
        Slot = mItems(k)
    End If
End Property

Public Property Let Slot(ByVal k As Long, ByVal v As Variant)
    mLog = mLog & "L" & k & ","
    mItems(k) = v
End Property

Public Property Set Slot(ByVal k As Long, ByVal v As Object)
    mLog = mLog & "S" & k & ","
    Set mItems(k) = v
End Property

Public Property Get Log() As String
    Log = mLog
End Property
