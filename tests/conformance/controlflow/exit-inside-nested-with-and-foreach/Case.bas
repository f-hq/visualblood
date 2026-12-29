Attribute VB_Name = "Case"
Option Explicit

Private Function EarlyExit() As String
    Dim c As New Collection
    c.Add "x": c.Add "y": c.Add "z"
    Dim v As Variant
    With c
        For Each v In c
            If v = "y" Then
                EarlyExit = "found:" & .Count
                Exit Function
            End If
        Next v
    End With
    EarlyExit = "none"
End Function

Public Function Probe() As String
    Dim a(1 To 3) As Long: a(1) = 10: a(2) = 20: a(3) = 30
    Dim r As String: r = EarlyExit()
    Dim v As Variant
    For Each v In a
        If v = 20 Then GoTo Escaped
    Next v
Escaped:
    a(1) = 99
    Probe = "8|" & r & "|" & a(1)
End Function
