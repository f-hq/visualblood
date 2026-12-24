' Statements outside of procedures run from the first to the last.
WScript.Echo "start"
Greet "first"
Dim total
total = Twice(4)
WScript.Echo total, TypeName(total)
Sub Greet(name)
    WScript.Echo "hello " & name
End Sub
Function Twice(n)
    Twice = n * 2
End Function
Sub Main()
    WScript.Echo "never called"
End Sub
If total = 8 Then WScript.Echo "eight" Else WScript.Echo "other"
Greet("last")
WScript.Echo "end"
