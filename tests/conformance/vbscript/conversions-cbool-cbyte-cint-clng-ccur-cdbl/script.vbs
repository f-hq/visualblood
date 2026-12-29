Option Explicit
Dim e1
On Error Resume Next
Dim bad
bad = CByte(256)
e1 = Err.Number
Err.Clear
On Error GoTo 0
WScript.Echo CBool(0) & "," & CBool(-3) & "|" & CByte(200) & "|" & _
             CInt(2.5) & "," & CInt(3.5) & "|" & CLng("123456") & "|" & _
             CCur("12.345") & "|" & Hex(255) & "," & Oct(63) & "|e=" & e1
