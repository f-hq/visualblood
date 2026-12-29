Option Explicit
Dim log
Function Tag(name, val)
    log = log & name
    Tag = val
End Function
Dim s, n
s = "p" & ":" & Tag("A", "1") & ":" & Tag("B", "2") & ":" & Tag("C", "3")
n = 1 + 2 + Tag("D", 10) + 3 + Tag("E", 20)
WScript.Echo s & "|" & n & "|" & log
