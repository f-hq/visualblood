VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Rect500"
Option Explicit
Implements IShape500

Private Property Get IShape500_Tag() As String
    IShape500_Tag = "R"
End Property

Private Function IShape500_Area(ByVal a As Long, ByVal b As Long) As Long
    IShape500_Area = a * b
End Function
