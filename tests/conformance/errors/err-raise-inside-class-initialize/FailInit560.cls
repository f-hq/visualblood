Attribute VB_Name = "FailInit560"
Option Explicit
Private Sub Class_Initialize()
    Err.Raise vbObjectError + 513, "FailInit560", "init-boom"
End Sub
