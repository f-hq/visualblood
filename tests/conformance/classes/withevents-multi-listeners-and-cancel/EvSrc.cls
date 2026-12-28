VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EvSrc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event BeforeAction(ByVal Name As String, ByRef Cancel As Boolean)

Public Function Fire(ByVal Name As String) As Boolean
    Dim c As Boolean
    c = False
    RaiseEvent BeforeAction(Name, c)
    Fire = c
End Function
