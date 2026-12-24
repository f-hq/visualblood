VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Part"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public N As Long

Private Sub Class_Initialize()
    partLog = partLog & "I"
End Sub

Private Sub Class_Terminate()
    partLog = partLog & "T" & N
End Sub
