Attribute VB_Name = "RunawayMacro"
Option Explicit

' The macro that everyone has met once. It ignores its errors, and it has many.
Public Sub Main()
    Dim attempts As Double
    On Error Resume Next
    Do
        attempts = attempts + 1
        Err.Raise 1998, "Accounting", "Not responding"
    Loop
    Debug.Print "You will not read this."
End Sub
