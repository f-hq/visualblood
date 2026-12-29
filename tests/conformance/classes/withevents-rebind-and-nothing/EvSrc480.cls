VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EvSrc480"
Option Explicit
Public Tag As String
Public Event Ping(ByVal src As String, ByRef n As Long)

Public Sub Fire(ByVal n As Long)
    Dim v As Long: v = n
    RaiseEvent Ping(Tag, v)
End Sub
