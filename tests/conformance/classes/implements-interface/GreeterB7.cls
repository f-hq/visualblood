VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GreeterB7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IGreeterB7

Private mPrefix As String
Private mCount As Long

Private Property Get IGreeterB7_Prefix() As String
    IGreeterB7_Prefix = mPrefix
End Property

Private Property Let IGreeterB7_Prefix(ByVal v As String)
    mPrefix = v
End Property

Private Function IGreeterB7_Greet(ByVal who As String) As String
    IGreeterB7_Greet = mPrefix & who
End Function

Private Sub IGreeterB7_Bump(ByVal n As Long)
    mCount = mCount + n
End Sub

Private Property Get IGreeterB7_Count() As Long
    IGreeterB7_Count = mCount
End Property
