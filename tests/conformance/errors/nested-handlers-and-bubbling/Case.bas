Attribute VB_Name = "Case"
Option Explicit

Private Function ChildHandled() As Long
    On Error Resume Next
    Dim x As Long: x = 1 \ 0
    ChildHandled = Err.Number
End Function

Private Sub ChildBubbles()
    Err.Raise 1001, "ChildMod", "boom"
End Sub

Public Function Probe() As String
    Dim c1 As Long: c1 = ChildHandled()
    Dim afterChild As Long: afterChild = Err.Number
    Dim caught As String
    On Error GoTo OuterHandler
    ChildBubbles
    caught = "none"
    GoTo Done
OuterHandler:
    caught = CStr(Err.Number) & ":" & Err.Source & ":" & Err.Description
    Resume Done
Done:
    Dim afterResume As Long: afterResume = Err.Number
    Probe = "8|" & CStr(c1) & "," & CStr(afterChild) & "|" & caught & "|" & CStr(afterResume)
End Function
