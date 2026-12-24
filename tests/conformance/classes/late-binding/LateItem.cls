VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LateItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Num As Long
Private mTag As Variant

Public Property Get Tag() As Variant
    Tag = mTag
End Property

Public Property Let Tag(ByVal v As Variant)
    mTag = v
End Property

Public Property Get Fixed() As Long
    Fixed = 42
End Property

Public Sub Bump(n As Long)
    n = n + 1
End Sub

Public Sub BumpAny(n As Variant)
    n = n + 10
End Sub

Public Function Add(ByVal a As Long, ByVal b As Long) As Long
    Add = a + b
End Function
