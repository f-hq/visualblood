Option Explicit
Dim i, out, x, sum
out = ""
For i = 5 To 1 Step -2
    If Len(out) > 0 Then out = out & ","
    out = out & i
Next
WScript.Echo out & "|end=" & i
sum = 0
For x = 0 To 2 Step 0.5
    sum = sum + x
Next
WScript.Echo sum & "|end=" & x
Dim a, b, stopAt
stopAt = ""
For a = 1 To 3
    For b = 1 To 3
        If b = 2 Then Exit For
        stopAt = stopAt & a & ":" & b & ";"
    Next
Next
WScript.Echo stopAt
