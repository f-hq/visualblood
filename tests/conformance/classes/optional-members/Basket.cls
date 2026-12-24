VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Basket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Total As Long

Public Function Line(ByVal a As Long, Optional ByVal b As Long = 8, Optional c As Variant) As String
    Line = "[" & a & "," & b & "," & IsMissing(c) & "]"
End Function

Public Property Get Size(Optional ByVal factor As Long = 3) As Long
    Size = factor * 2
End Property

Public Property Let Size(Optional ByVal factor As Long = 3, ByVal value As Long)
    Total = Total + factor * value
End Property
