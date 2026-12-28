Option Explicit
Dim emptyArr, emptySp, x, cnt
emptyArr = Array()
emptySp = Split("")
cnt = 0
For Each x In emptyArr
    cnt = cnt + 1
Next
For Each x In emptySp
    cnt = cnt + 1
Next
Dim nums, s
nums = Array(10, 20, 30, 40)
s = ""
For Each x In nums
    If x = 30 Then Exit For
    s = s & x & ","
Next
WScript.Echo cnt & "|" & s
