Attribute VB_Name = "Case"
Option Explicit

Private Function EarlyExit() As String
    Dim a As New WNode480, b As New WNode480, c As New WNode480
    a.Val = "A": b.Val = "B": c.Val = "C"
    With a
        With b
            With c
                EarlyExit = .Val
                Exit Function
            End With
        End With
    End With
End Function

Public Function Probe() As String
    WNodeGlobals480.TermCount = 0
    Dim s As String: s = EarlyExit()
    Probe = "8|" & s & "|terms=" & WNodeGlobals480.TermCount
End Function
