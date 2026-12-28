Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim vPart As String, irPart As String
    vPart = CStr(Val(" 1 2 3 ")) & "|" & CStr(Val("1.5D+2")) & "|" & CStr(Val("&HFFFF")) & "|" & CStr(Val("&HFFFF&")) & "|" & CStr(Val("&O77")) & "|" & CStr(Val("&O177777")) & "|" & CStr(Val("&O177777&")) & "|" & CStr(Val("12,345")) & "|" & CStr(Val("-")) & "|" & CStr(Val("+5"))
    irPart = CStr(InStrRev("abab", "ab", 4)) & "|" & CStr(InStrRev("abab", "ab", 3)) & "|" & CStr(InStrRev("abab", "ab", 2)) & "|" & CStr(InStrRev("abc", "", 2)) & "|" & CStr(InStrRev("abc", "", 10)) & "|" & CStr(InStrRev("abc", "a", 10))
    Probe = "8|" & vPart & "||" & irPart
End Function
