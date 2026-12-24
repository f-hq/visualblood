VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LifeItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String
Public Child As LifeItem

Private Sub Class_Initialize()
    LifeLog "init"
End Sub

Private Sub Class_Terminate()
    LifeLog "end:" & Name
End Sub
