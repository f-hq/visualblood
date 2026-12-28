Option Explicit
Dim s, u, l, r
s = ChrW(945) & ChrW(946) & ChrW(233)
u = UCase("caf" & ChrW(233))
l = LCase("CAF" & ChrW(201))
r = StrReverse("a" & ChrW(233) & "b")
WScript.Echo Len(s) & "|" & AscW(Mid(s, 1, 1)) & "," & AscW(Mid(s, 2, 1)) & "," & AscW(Mid(s, 3, 1))
WScript.Echo AscW(Right(u, 1)) & "," & AscW(Right(l, 1)) & "|" & AscW(Mid(r, 1, 1)) & "," & AscW(Mid(r, 2, 1)) & "," & AscW(Mid(r, 3, 1))
