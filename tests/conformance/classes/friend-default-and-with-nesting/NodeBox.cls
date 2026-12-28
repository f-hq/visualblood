VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "NodeBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Tag As String
Public LogBuf As String
Public LogOwner As NodeBox

Friend Property Get Secret() As String
    Secret = "sec:" & Tag
End Property

Private Sub Class_Terminate()
    If Not LogOwner Is Nothing Then
        LogOwner.LogBuf = LogOwner.LogBuf & "term(" & Tag & "),"
    End If
End Sub
