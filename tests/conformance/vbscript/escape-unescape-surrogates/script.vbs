Option Explicit
Dim sBmp, sSur, eBmp, eSur, uSur
sBmp = "a " & ChrW(&H00E9) & ChrW(&H4E2D)
eBmp = Escape(sBmp)
WScript.Echo eBmp & "|" & CStr(Unescape(eBmp) = sBmp)

sSur = "hi" & ChrW(&HD83D) & ChrW(&HDE00) & "!"
eSur = Escape(sSur)
uSur = Unescape(eSur)
WScript.Echo eSur & "|" & CStr(uSur = sSur) & "|" & Len(uSur)
WScript.Echo CStr(Unescape("%uD83D%uDE00") = (ChrW(&HD83D) & ChrW(&HDE00)))
