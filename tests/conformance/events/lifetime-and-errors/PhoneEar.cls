VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PhoneEar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents Phone As PhoneSource
Public Name As String

Public Sub Ring()
    Phone.Fire 7
End Sub

Private Sub Phone_Changed(ByVal n As Long)
    PhoneLog = PhoneLog & Name & CStr(n)
    On Error Resume Next
    Err.Raise 77
End Sub

Private Sub Class_Terminate()
    Phone.Fire 9
    PhoneLog = PhoneLog & "bye" & Name & " "
End Sub
