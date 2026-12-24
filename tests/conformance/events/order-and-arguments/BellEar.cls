VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BellEar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents bell As BellSource
Private mName As String

Public Sub Follow(ByVal source As BellSource, ByVal n As String)
    Set bell = source
    mName = n
End Sub

Private Sub bell_Changed(ByVal n As Long)
    BellLog = BellLog & mName & CStr(n)
End Sub

Private Sub bell_Ask(answer As Long, ByVal who As String)
    BellLog = BellLog & mName & CStr(answer) & who & " "
    answer = answer * 2 + 1
End Sub
