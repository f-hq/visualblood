VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WNode480"
Option Explicit
Public Val As String
Private Sub Class_Terminate()
    WNodeGlobals480.TermCount = WNodeGlobals480.TermCount + 1
End Sub
