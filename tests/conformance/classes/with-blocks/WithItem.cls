VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WithItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Num As Long
Public Name As String
Public Child As WithItem

Public Sub Add(ByVal n As Long)
    Num = Num + n
End Sub
