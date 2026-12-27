Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    Dim b1 As Long, b2 As Long, b3 As Long, b4 As Long, b5 As Long, b6 As Long
    Dim mb As String, lb As String, rb As String
    s = "ab" & ChrW(&H3B1) & "cd"
    b1 = InStrB(s, "b")
    b2 = InStrB(s, ChrW(&H3B1))
    b3 = InStrB(2, "abc", "b")
    b4 = InStrB(1, "AbC", "b", vbTextCompare)
    b5 = InStrB(1, "abc", "")
    b6 = InStrB(99, "abc", "")
    mb = MidB$(s, 3, 4)
    lb = LeftB$(s, 4)
    rb = RightB$(s, 4)
    Probe = "8|" & CStr(b1) & "," & CStr(b2) & "," & CStr(b3) & "," & CStr(b4) & "," & CStr(b5) & "," & CStr(b6) & "|" & CStr(AscW(Left$(mb, 1))) & "," & CStr(AscW(Right$(mb, 1))) & "," & lb & "," & rb
End Function
