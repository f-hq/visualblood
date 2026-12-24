' Calls Windows itself.
Declare PtrSafe Function Beep Lib "kernel32" () As Long

Sub Main()
    On Error Resume Next
    Debug.Print Beep()
End Sub
