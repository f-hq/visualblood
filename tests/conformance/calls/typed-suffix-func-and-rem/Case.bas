Attribute VB_Name = "Case"
Option Explicit
Rem......ModuleBanner
Private Function ajusta$(ByVal n As Long)
    Rem---InsideBanner
    If n <= 0 Then
        ajusta$ = "0"
    Else
        ajusta$ = "v=" & CStr(n)
    End If
End Function

Public Function Probe() As String
    Dim s$, b As New Box
    s$ = ajusta$(7) & "|" & ajusta(9) & "|" & ajusta$(0) : REM***AfterColon
    Probe = "8|" & s$ & "|" & b.Tag$(5) & "|" & b.Tag(6)
End Function
