VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "UnwindItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String

Private Sub Class_Terminate()
    UnwindText = UnwindText & "end:" & Name & " "
    On Error Resume Next
    Err.Raise 9
End Sub
