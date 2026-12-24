Attribute VB_Name = "Case"
Option Explicit

Private Function Show(ByVal v As Variant) As String
    Show = CStr(VarType(v)) & "[" & CStr(v) & "] "
End Function

Public Function Probe() As String
    Dim s As String
    Dim v As Variant
    s = UCase$("éüñøþ šœž ÿ ß µ ª ÷ €") & " " & LCase$("ÉÜÑØÞ ŠŒŽ Ÿ ß × €") & " "
    s = s & Show(UCase("Straße façade")) & Show(LCase("ÀÉÎÕÜ Æ Ð"))
    s = s & CStr(Len(UCase$("ßÿ"))) & CStr(UCase$("é") = "É") & CStr(UCase$(LCase$("ÀŸ")) = "ÀŸ") & " "
    s = s & Show(UCase(v)) & Show(LCase(1.5)) & Show(UCase(True)) & Show(UCase(1E+20)) & Show(LCase(1E+20))
    v = Null
    s = s & CStr(VarType(UCase(v))) & CStr(VarType(LCase(v)))
    On Error Resume Next
    s = s & UCase$(v)
    s = s & " " & CStr(Err.Number)
    Probe = CStr(VarType(s)) & "|" & s
End Function
