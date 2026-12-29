VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EvSink480"
Option Explicit
Private WithEvents mSrc As EvSrc480
Public Log As String

Public Sub Bind(ByVal s As EvSrc480)
    Set mSrc = s
End Sub

Public Sub Unbind()
    Set mSrc = Nothing
End Sub

Private Sub mSrc_Ping(ByVal src As String, ByRef n As Long)
    If Len(Log) > 0 Then Log = Log & ","
    Log = Log & src & ":" & n
End Sub
