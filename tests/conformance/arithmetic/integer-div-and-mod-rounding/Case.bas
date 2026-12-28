Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim s As String
    s = (3.5 \ 2) & "," & (2.5 \ 2) & "," & (-3.5 \ 2) & "," & (-2.5 \ 2)
    s = s & "|" & (7.5 Mod 3) & "," & (6.5 Mod 3) & "," & (-7.5 Mod 3) & "," & (7 \ 2.5)
    Dim e1 As Long, e2 As Long
    On Error Resume Next
    Err.Clear: Dim z1 As Long: z1 = 10 \ 0: e1 = Err.Number
    Err.Clear: Dim z2 As Long: z2 = 10 Mod 0: e2 = Err.Number
    On Error GoTo 0
    Probe = "8|" & s & "|e=" & e1 & "," & e2
End Function
