VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GuardProp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mAge As Long

Public Property Get Age() As Long
    Age = mAge
End Property

Public Property Let Age(ByVal v As Long)
    If v < 0 Then
        Err.Raise vbObjectError + 101, "GuardProp.Age", "negative"
    End If
    mAge = v
End Property
