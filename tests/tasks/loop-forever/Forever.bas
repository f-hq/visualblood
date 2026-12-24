Attribute VB_Name = "Forever"
Option Explicit

' Every error is ignored, so only the instruction limit can end this.
Sub Main()
    Dim n As Long
    On Error Resume Next
    Do
        n = n + 1
        Err.Raise 5
    Loop
End Sub
