Option Explicit

' Step 0 is legal. The loop makes progress in every sense except the numeric one.
Public Sub Main()
    Dim i As Long
    For i = 1 To 10 Step 0
    Next i
    Debug.Print "You will not read this."
End Sub
