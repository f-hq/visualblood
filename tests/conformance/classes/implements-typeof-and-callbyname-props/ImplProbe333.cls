VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ImplProbe333"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IfaceProbe333

Private mLabel As String
Private mPeer As ImplProbe333

Public Property Get Label() As String
    Label = mLabel
End Property

Public Property Let Label(ByVal v As String)
    mLabel = v
End Property

Public Property Get Peer() As ImplProbe333
    Set Peer = mPeer
End Property

Public Property Set Peer(ByVal v As ImplProbe333)
    Set mPeer = v
End Property

Private Function IfaceProbe333_Describe() As String
    IfaceProbe333_Describe = "impl:" & mLabel
End Function
