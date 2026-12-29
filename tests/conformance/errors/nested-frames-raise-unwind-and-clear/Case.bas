Attribute VB_Name = "Case"
Option Explicit

Private Sub Boom()
    Err.Raise 512, "BoomSrc", "boom desc"
End Sub

Private Sub Middle()
    On Error GoTo LocalTrap
    On Error GoTo 0
    Boom
    Exit Sub
LocalTrap:
    Err.Raise 999
End Sub

Private Sub InnerClear()
    On Error Resume Next
    Dim x As Long: x = 1 / 0
End Sub

Public Function Probe() As String
    Dim caught As String
    caught = "none"
    On Error GoTo OuterTrap
    Middle
    GoTo AfterTrap
OuterTrap:
    caught = Err.Number & ":" & Err.Source & ":" & Err.Description
    Resume Next
AfterTrap:
    Dim afterResume As Long: afterResume = Err.Number
    InnerClear
    Dim afterSub As Long: afterSub = Err.Number
    Probe = "8|" & caught & "|" & afterResume & "|" & afterSub
End Function
