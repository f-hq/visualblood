Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim i As Long, lim As Long, st As Long, cnt As Long
    lim = 4: st = 1
    For i = 1 To lim Step st
        cnt = cnt + 1
        lim = 100
        st = 10
    Next i
    Dim z1 As Long, z2 As Long, k As Long
    For k = 5 To 1
        z1 = z1 + 1
    Next k
    Dim after1 As Long: after1 = k
    For k = 1 To 5 Step -1
        z2 = z2 + 1
    Next k
    Dim after2 As Long: after2 = k
    Dim f As Double, fcnt As Long
    For f = 0 To 1 Step 0.25
        fcnt = fcnt + 1
    Next f
    Dim mut As String
    For i = 1 To 6
        mut = mut & i & ","
        If i = 2 Then i = 4
    Next i
    Probe = "8|" & cnt & "," & i & "|" & z1 & "," & after1 & "|" & z2 & "," & after2 & "|" & fcnt & "|" & mut
End Function
