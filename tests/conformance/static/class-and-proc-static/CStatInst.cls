VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CStatInst"
Option Explicit

Public Function Bump() As Long
    Static n As Long
    n = n + 1
    Bump = n
End Function
