VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StaticBox500"
Option Explicit
Private mInst As Long

Public Function StepCount() As String
    Static sLocal As Long
    sLocal = sLocal + 1
    mInst = mInst + 1
    StepCount = sLocal & ":" & mInst
End Function
