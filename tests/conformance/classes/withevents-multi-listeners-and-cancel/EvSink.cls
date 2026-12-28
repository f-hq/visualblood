VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EvSink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mSrc As EvSrc
Private mTag As String
Private mSetCancel As Boolean
Public Log As String

Public Sub Init(ByVal s As EvSrc, ByVal tag As String, ByVal setCancel As Boolean)
    Set mSrc = s
    mTag = tag
    mSetCancel = setCancel
    Log = ""
End Sub

Private Sub mSrc_BeforeAction(ByVal Name As String, ByRef Cancel As Boolean)
    Log = mTag & ":" & Name & ":" & CStr(Cancel)
    If mSetCancel Then Cancel = True
End Sub
