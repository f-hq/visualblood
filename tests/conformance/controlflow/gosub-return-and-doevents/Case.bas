Attribute VB_Name = "Case"
Option Explicit

Private Function TryStrayReturn() As Long
    On Error Resume Next
    Return
    TryStrayReturn = Err.Number
    Err.Clear
End Function

Public Function Probe() As String
    Dim acc As String
    acc = "A"
    GoSub Sub1
    acc = acc & "E"
    GoTo Done
Sub1:
    acc = acc & "B"
    GoSub Sub2
    acc = acc & "D"
    Return
Sub2:
    acc = acc & "C"
    Return
Done:
    Dim dv As Variant
    dv = DoEvents()
    Probe = "8|" & acc & "," & TryStrayReturn() & "," & VarType(dv) & "," & dv
End Function
