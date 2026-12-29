Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim out As String, k As Long
    For k = 1 To 3
        If k = 2 Then GoSub Sub2 Else GoSub Sub1
        out = out & ";"
    Next k
    GoTo AfterSubs
Sub1:
    out = out & "S1"
    GoSub Inner
    Return
Sub2:
    out = out & "S2"
    Return
Inner:
    out = out & "(in)"
    Return
AfterSubs:
    Probe = "8|" & out
End Function
