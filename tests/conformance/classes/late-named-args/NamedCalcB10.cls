VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "NamedCalcB10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mTag As String

Public Property Let Tag(ByVal suffix As String, ByVal v As String)
    mTag = v & suffix
End Property

Public Property Get Tag(ByVal suffix As String) As String
    Tag = mTag & suffix
End Property

Public Function Calc(ByVal a As Long, ByVal b As Long, Optional ByVal c As Long = 3) As Long
    Calc = a * 10 + b + c
End Function
