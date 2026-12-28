VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BoxProp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public PublicNum As Long
Private mVal As Long

Public Property Get Val() As Long
Attribute Val.VB_UserMemId = 0
    Val = mVal
End Property

Public Property Let Val(ByVal v As Long)
    mVal = v
End Property
