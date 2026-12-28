Attribute VB_Name = "Case"
Option Explicit
Private Sub Level3()
    Err.Raise 555, "L3", "boom"
End Sub

Private Sub Level2(ByVal logCol As Collection)
    Dim g As New Guard
    g.Tag = "L2"
    Set g.LogBox = logCol
    Level3
End Sub

Public Function Probe() As String
    Dim logCol As New Collection
    Dim caught As String
    On Error GoTo CatchIt
    Level2 logCol
    GoTo Done
CatchIt:
    caught = CStr(Err.Number) & ":" & Err.Source & ":" & Err.Description
    Resume Done
Done:
    Dim s As String, item As Variant
    For Each item In logCol
        If Len(s) > 0 Then s = s & ","
        s = s & CStr(item)
    Next item
    Probe = "8|" & caught & "|" & s
End Function
