Attribute VB_Name = "Case"
Option Explicit

Const K = -1.5!
Const C = -2.75@
Const M = 1.5@ + 1
Const R = 0.1! * 3
Const P As Currency = 19.99@ * 2
Const D = #1/1/2024# + 1

Private Function OptS(Optional x As Single = -1.5!) As String
    OptS = TypeName(x) & "=" & CStr(x)
End Function

Private Function OptC(Optional v As Currency = -0.5@) As String
    OptC = TypeName(v) & "=" & CStr(v)
End Function

Public Function Probe() As String
    Probe = "8|" & TypeName(K) & ":" & CStr(K) & "," & _
        TypeName(C) & ":" & CStr(C) & "," & _
        TypeName(M) & ":" & CStr(M) & "," & _
        TypeName(R) & ":" & CStr(R) & "," & _
        TypeName(P) & ":" & CStr(P) & "," & _
        TypeName(D) & ":" & Format(D, "yyyy-mm-dd") & ":" & CStr(CDbl(D)) & "," & _
        OptS() & "," & OptC()
End Function
