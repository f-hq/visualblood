Attribute VB_Name = "Case"
Option Explicit

Private Function Failure() As String
    Failure = "E" & CStr(Err.Number) & " "
    Err.Clear
End Function

Public Function Probe() As String
    Dim s As String
    Dim t As String
    Dim v As Variant
    Dim i As Long
    s = Chr(65) & Chr$(128) & Chr(150) & ChrW(8364) & ChrW$(-32256) & Chr("66") & Chr(65.5) & " "
    s = s & VarType(Chr(65)) & VarType(ChrW$(65)) & VarType(Asc("A")) & VarType(AscW("A")) & " "
    For i = 128 To 159
        s = s & AscW(Chr(i)) & ","
    Next i
    s = s & " " & Asc("Az") & "," & Asc(ChrW(8364)) & "," & Asc(ChrW(937)) & "," & Asc(ChrW(26085)) & "," & Asc(ChrW(65345)) & "," & Asc(ChrW(257)) & "," & Asc(ChrW(128)) & "," & Asc(ChrW(129)) & "," & Asc(1.5)
    s = s & " " & AscW(ChrW(8364)) & "," & AscW(ChrW(65535)) & "," & AscW(ChrW(32768)) & " "
    t = "x" & ChrW(&HD83D) & ChrW(&HDE00)
    s = s & Len(t) & AscW(Mid$(t, 2)) & " "
    On Error Resume Next
    v = Chr(256): s = s & Failure()
    v = Chr(-1): s = s & Failure()
    v = ChrW(65536): s = s & Failure()
    v = ChrW(-32769): s = s & Failure()
    v = Chr(Null): s = s & Failure()
    v = Asc(""): s = s & Failure()
    v = AscW(""): s = s & Failure()
    v = Asc(Null): s = s & Failure()
    v = Asc("d") * 400: s = s & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
