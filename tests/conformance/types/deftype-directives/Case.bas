Attribute VB_Name = "Case"
DefInt A-N
DefLng O-S
DefStr T-Z
Option Explicit

Public Function Probe() As String
    Dim a, n, o, s, t, z
    Dim aL&, tI%, oS$
    Probe = "8|" & TypeName(a) & "," & TypeName(n) & "," & TypeName(o) & "," & TypeName(s) & "," & TypeName(t) & "," & TypeName(z) & "," & TypeName(aL) & "," & TypeName(tI) & "," & TypeName(oS)
End Function
