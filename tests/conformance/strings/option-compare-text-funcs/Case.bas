Attribute VB_Name = "Case"
Option Explicit
Option Compare Text

Public Function Probe() As String
    Dim r As String
    r = CStr("abc" = "ABC") & "|" & CStr("abc" < "ABD") & "|" & CStr("Z" > "a")
    r = r & "|" & CStr("Hello" Like "h*O") & "|" & CStr("b" Like "[A-C]")
    Dim sc As String
    Select Case "Beta"
        Case "alpha": sc = "1"
        Case "BETA": sc = "2"
        Case Else: sc = "0"
    End Select
    r = r & "|" & sc
    r = r & "|" & CStr(InStr(1, "Hello World", "WORLD"))
    r = r & "|" & CStr(InStrRev("Hello World", "WORLD"))
    r = r & "|" & Replace("aAbBaA", "a", "x")
    Dim sp() As String
    sp = Split("oneXtwoxthree", "x")
    r = r & "|" & Join(sp, "-")
    Dim fl() As String
    fl = Filter(Array("Apple", "banana", "APRICOT"), "ap")
    r = r & "|" & Join(fl, ",")
    r = r & "|" & CStr(StrComp("abc", "ABC"))
    Probe = r
End Function
