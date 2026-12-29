Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String: s = "abc"
    Dim u As String: u = ChrW$(&H3B1) & ChrW$(&H3B2)
    Dim a As String, b As String
    a = LenB(s) & "|" & LenB(u) & "|" & AscB("A") & "|" & AscB(u) & "|" & AscB(ChrB$(200))
    b = LenB(LeftB$(s, 4)) & ":" & LeftB$(s, 4) & "|" & LenB(RightB$(s, 2)) & ":" & RightB$(s, 2) & "|" & LenB(MidB$(s, 3, 2)) & ":" & MidB$(s, 3, 2) & "|" & InStrB(1, s, ChrB$(98)) & "|" & InStrB(1, s, "b")
    Probe = "8|" & a & "||" & b
End Function
