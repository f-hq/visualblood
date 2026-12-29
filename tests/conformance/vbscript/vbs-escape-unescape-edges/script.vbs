Option Explicit
Dim s1, s2, s3, s4
s1 = Escape("hello world! @*_+-./")
s2 = Escape("a=1&b=2%3")
s3 = Unescape("hello%20world%21%20%3D%26")
s4 = AscW(Unescape("%u03B1")) & "," & Unescape("a%2") & "," & Unescape("a%ZZb")
WScript.Echo s1
WScript.Echo s2
WScript.Echo s3
WScript.Echo s4
