Attribute VB_Name = "Case"
Option Explicit
DefInt A-C
DefLng D-F
DefDbl G-I
DefCur J-L
DefStr M-O
DefBool P-R
DefByte S

Private Function DefAdd(a, d)
    DefAdd = a + d
End Function

Private Function MakeName(m)
    MakeName = m & "!"
End Function

Public Function Probe() As String
    Dim a, d, g, j, m, p, s
    Dim aLong&, mInt%
    Dim expStr As String
    Dim r1 As Variant: r1 = DefAdd(2, 3)
    Dim r2 As Variant: r2 = MakeName("hi")
    Probe = "8|" & TypeName(a) & "," & TypeName(d) & "," & TypeName(g) & "," & TypeName(j) & "," & TypeName(m) & "," & TypeName(p) & "," & TypeName(s) & "|" & TypeName(aLong) & "," & TypeName(mInt) & "," & TypeName(expStr) & "|" & TypeName(r1) & ":" & r1 & "|" & TypeName(r2) & ":" & r2
End Function
