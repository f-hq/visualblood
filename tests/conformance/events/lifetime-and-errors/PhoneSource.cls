VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PhoneSource"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event Changed(ByVal n As Long)
Public Event Ask(answer As Long, ByVal who As String)
Public Name As String

Public Sub Fire(ByVal n As Long)
    PhoneLog = PhoneLog & "<"
    RaiseEvent Changed(n)
    PhoneLog = PhoneLog & "> "
End Sub

Public Function AskAll(ByVal first As Long) As Long
    AskAll = first
    RaiseEvent Ask(AskAll, Name)
End Function

Private Sub Class_Terminate()
    PhoneLog = PhoneLog & "end" & Name & " "
End Sub
