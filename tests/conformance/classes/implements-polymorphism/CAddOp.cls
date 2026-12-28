VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CAddOp"
Option Explicit
Implements IOpPoly

Private Function IOpPoly_Apply(ByVal x As Long, ByVal y As Long) As Long
    IOpPoly_Apply = x + y
End Function
