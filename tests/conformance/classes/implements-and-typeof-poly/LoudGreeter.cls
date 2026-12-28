Attribute VB_Name = "LoudGreeter"
Option Explicit
Implements IGreeter

Private mPrefix As String

Public Sub Init(ByVal p As String)
    mPrefix = p
End Sub

Private Property Get IGreeter_Prefix() As String
    IGreeter_Prefix = mPrefix
End Property

Private Function IGreeter_Say(ByVal who As String) As String
    IGreeter_Say = mPrefix & ":" & UCase$(who)
End Function
