Attribute VB_Name = "Case"
Option Explicit

Private Type Box
    n As Long
End Type

Private gItems() As Box

Private Sub EarlyExit()
    With gItems(4)
        .n = .n + 1
        Exit Sub
    End With
End Sub

Private Sub ByRefWith(ByRef b As Box, ByRef errOut As Long)
    With b
        On Error Resume Next
        Err.Clear
        Erase gItems
        errOut = Err.Number
        On Error GoTo 0
        .n = 12
    End With
End Sub

Public Function Probe() As String
    ReDim gItems(1 To 4)
    gItems(4).n = 7
    Dim e1 As Long, e2 As Long, e3 As Long, e4 As Long, e5 As Long, e6 As Long
    With gItems(4)
        On Error Resume Next
        Err.Clear
        Erase gItems
        e1 = Err.Number
        Err.Clear
        ReDim gItems(1 To 5)
        e2 = Err.Number
        On Error GoTo 0
        .n = 9
    End With

    On Error Resume Next
    Err.Clear
    ReDim Preserve gItems(1 To 5)
    e3 = Err.Number
    Dim u1 As Long: u1 = UBound(gItems)
    Dim v1 As Long: v1 = gItems(4).n

    EarlyExit
    Err.Clear
    ReDim Preserve gItems(1 To 6)
    e4 = Err.Number
    Dim u2 As Long: u2 = UBound(gItems)

    ByRefWith gItems(4), e5
    Err.Clear
    ReDim Preserve gItems(1 To 7)
    e6 = Err.Number
    Dim u3 As Long: u3 = UBound(gItems)
    Dim v3 As Long: v3 = gItems(4).n
    On Error GoTo 0

    Probe = "8|" & e1 & "," & e2 & "|" & e3 & "," & u1 & "," & v1 & "|" & e4 & "," & u2 & "|" & e5 & "," & e6 & "," & u3 & "," & v3
End Function
