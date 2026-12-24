VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RadioEar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents Station As RadioSource
Public Other As RadioEar
Public Name As String
Public Mode As Long

Private Sub Station_Changed(ByVal n As Long)
    RadioLog = RadioLog & Name & CStr(n)
    If Mode = 1 Then
        Mode = 0
        Set Other.Station = Station
    ElseIf Mode = 2 Then
        Mode = 0
        Set Other.Station = Nothing
    ElseIf Mode = 3 Then
        Set Station = Nothing
    ElseIf Mode = 4 And n > 0 Then
        Station.Fire n - 1
    End If
End Sub
