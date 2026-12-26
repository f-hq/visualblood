VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mVal As Long
Private mObj As Object

Public Function Add(ByVal x As Long) As Long
    mVal = mVal + x
    Add = mVal
End Function

Public Property Get Value() As Long
    Value = mVal
End Property

Public Property Let Value(ByVal v As Long)
    mVal = v
End Property

Public Property Get Ref() As Object
    Set Ref = mObj
End Property

Public Property Set Ref(ByVal o As Object)
    Set mObj = o
End Property
