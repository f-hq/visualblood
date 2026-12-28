Attribute VB_Name = "Case"
Option Explicit

Private Type ItemBox
    data() As Long
End Type

Private gBoxes() As ItemBox

Private Sub VisitLock(ByRef a() As Long, ByRef out As String)
    Dim e As Variant
    On Error Resume Next
    For Each e In a
        out = out & CStr(e) & ":"
        Erase gBoxes
        out = out & CStr(Err.Number) & ";"
    Next e
End Sub

Private Sub VisitPlain(ByRef a() As Long, ByRef out As String)
    Dim e As Variant
    For Each e In a
        out = out & CStr(e) & ","
    Next e
End Sub

Private Sub VisitEarlyExit(ByRef a() As Long, ByRef out As String)
    Dim e As Variant
    For Each e In a
        out = out & CStr(e)
        Exit For
    Next e
End Sub

Public Function Probe() As String
    Dim s1 As String, s2 As String, s3 As String
    ReDim gBoxes(1 To 1)
    ReDim gBoxes(1).data(1 To 2)
    gBoxes(1).data(1) = 49: gBoxes(1).data(2) = 55
    VisitLock gBoxes(1).data, s1

    Dim p As ItemBox
    ReDim p.data(1 To 2)
    p.data(1) = 11: p.data(2) = 22
    VisitPlain p.data, s2
    On Error Resume Next
    Err.Clear
    ReDim Preserve p.data(1 To 3)
    Dim e1 As Long: e1 = Err.Number
    Dim u1 As Long: u1 = UBound(p.data)
    VisitEarlyExit p.data, s3
    Err.Clear
    ReDim Preserve p.data(1 To 4)
    Dim e2 As Long: e2 = Err.Number
    Dim u2 As Long: u2 = UBound(p.data)
    Probe = "8|" & s1 & "|" & s2 & CStr(e1) & ":" & CStr(u1) & "|" & s3 & ":" & CStr(e2) & ":" & CStr(u2)
End Function
