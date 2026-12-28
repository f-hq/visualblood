Option Explicit
WScript.Echo Escape("Hello World! @*_+-./~?#&= ")
WScript.Echo Escape("A-Z0-9" & ChrW(&HE9) & ChrW(&H20AC))
WScript.Echo Unescape("Hello%20World%21%20%40%2A_%2B-.%2F")
WScript.Echo AscW(Left(Unescape("%E9%u20AC"), 1)) & "|" & AscW(Right(Unescape("%E9%u20AC"), 1))
WScript.Echo Unescape("bad%2%ZZ%u123%uZZZZ+ok")
Dim v, e1, e2
On Error Resume Next
Err.Clear: v = Escape(Null): e1 = Err.Number
Err.Clear: v = Unescape(Null): e2 = Err.Number
On Error GoTo 0
WScript.Echo e1 & "|" & e2
WScript.Echo Escape("") & "|" & Unescape("")
