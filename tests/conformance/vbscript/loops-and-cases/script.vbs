Dim i, s
For i = 3 To 1 Step -1
    s = s & i
Next
WScript.Echo s, i
For i = 32766 To 32768
    s = TypeName(i)
Next
WScript.Echo s, i
For i = 1 To "2"
    WScript.Echo i, TypeName(i)
Next
For i = 0 To 1 Step 0.5
    If i > 0 Then Exit For
Next
WScript.Echo i
Do While i < 3
    i = i + 1
    If i > 2 Then Exit Do
Loop
Do
    i = i - 1
Loop Until i < 0
WScript.Echo i
While i < 1 : i = i + 1 : Wend
Select Case i
Case 1, 2
    WScript.Echo "one or two"
Case 0.5
    WScript.Echo "half"
Case Else
    WScript.Echo "else"
End Select
If i = 9 Then
    WScript.Echo "nine"
ElseIf i > 0 Then WScript.Echo "more"
End If
