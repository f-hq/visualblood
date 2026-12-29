Option Explicit
Dim i, lim, stp, s1, s2, s3, x, s4
lim = 4: stp = 1
For i = 1 To lim Step stp
    s1 = s1 & i
    lim = 100: stp = 50
Next
For i = 5 To 1 Step -2
    s2 = s2 & i
Next
For i = 1 To 10
    If i = 4 Then Exit For
    s3 = s3 & i
Next
For x = 0 To 1 Step 0.25
    If Len(s4) > 0 Then s4 = s4 & ","
    s4 = s4 & CStr(x)
Next
WScript.Echo s1 & "|" & s2 & "|" & s3 & ":" & i & "|" & s4 & ":" & x
