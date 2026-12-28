Option Explicit
WScript.Echo RGB(255, 0, 0) & "|" & RGB(0, 255, 0) & "|" & RGB(0, 0, 255) & "|" & RGB(10, 20, 30)
WScript.Echo Hex(-1) & "|" & Hex(-100000) & "|" & Oct(-1) & "|" & Oct(64)
WScript.Echo CByte(255) & "|" & CInt(2.5) & "|" & CInt(3.5) & "|" & CLng(-2.5) & "|" & CBool(0) & "|" & CBool(-5)
