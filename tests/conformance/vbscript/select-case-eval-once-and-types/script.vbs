Option Explicit
Dim ticks: ticks = 0
Function Pick(v)
    ticks = ticks + 1
    Pick = v
End Function
Dim hit: hit = ""
Select Case Pick(3)
    Case 1, 2: hit = "a"
    Case 3, 4: hit = "b"
    Case Else: hit = "c"
End Select
Dim nh: nh = "else"
Select Case Null
    Case Null: nh = "null"
    Case Else: nh = "not-null"
End Select
WScript.Echo hit & "|" & ticks & "|" & nh
