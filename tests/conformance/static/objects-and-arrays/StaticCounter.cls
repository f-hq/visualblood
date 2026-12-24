VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StaticCounter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function Hit() As Long
    Static n As Long
    n = n + 1
    Hit = n
End Function

Public Property Get Step3() As Long
    Static n As Long
    n = n + 3
    Step3 = n
End Property
