Dim i, r, v
Function E()
    E = "E" & Err.Number & " "
    Err.Clear
End Function
For i = 128 To 159
    r = r & AscW(Chr(i)) & ","
Next
WScript.Echo r
WScript.Echo Asc("Az") & "," & Asc(ChrW(8364)) & "," & Asc(ChrW(937)) & "," & Asc(ChrW(26085)) & "," & AscW(ChrW(65535)) & "," & VarType(Asc("a")) & Chr(65) & Chr("66") & ChrW(67)
WScript.Echo String(3, "xy") & String(2, 65) & String(1, 322) & "[" & String(0, "a") & "]" & Len(ChrW(&HD83D) & ChrW(&HDE00))
On Error Resume Next
r = ""
v = Chr(256): r = r & E
v = ChrW(65536): r = r & E
v = Asc(""): r = r & E
v = Asc(Null): r = r & E
v = String(-1, "a"): r = r & E
v = String(1, ""): r = r & E
v = String(1, 70000): r = r & E
WScript.Echo r
