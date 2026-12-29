Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String, f As String * 5
    s = "12345"
    LSet s = "ab"
    Dim a As String: a = "[" & s & "]"
    s = "12345"
    RSet s = "ab"
    a = a & "|[" & s & "]"
    s = "123"
    LSet s = "abcdef"
    a = a & "|[" & s & "]"
    s = ""
    LSet s = "abc"
    a = a & "|[" & s & "]"
    LSet f = "hi"
    Dim b As String: b = "[" & f & "]"
    RSet f = "hi"
    b = b & "|[" & f & "]"
    s = "1234"
    LSet s = ChrW$(&H3B1) & ChrW$(&H3B2)
    b = b & "|" & AscW(Mid$(s, 1, 1)) & "," & AscW(Mid$(s, 2, 1)) & "," & AscW(Mid$(s, 3, 1)) & "," & AscW(Mid$(s, 4, 1)) & ":" & Len(s)
    Probe = "8|" & a & "||" & b
End Function
