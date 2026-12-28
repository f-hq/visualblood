VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CMultiEmit"
Option Explicit

Public Event Changed(ByVal tag As String, ByRef val As Long, ByRef cancel As Boolean)

Public Function Fire(ByVal tag As String, ByVal initVal As Long) As String
    Dim v As Long
    Dim c As Boolean
    v = initVal
    c = False
    RaiseEvent Changed(tag, v, c)
    Fire = v & ":" & CStr(c)
End Function
