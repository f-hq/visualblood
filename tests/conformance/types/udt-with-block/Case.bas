Attribute VB_Name = "Case"
Option Explicit

Private Type Item
    x As Long
    label As String
    nums(1 To 2) As Long
End Type

Public Function Probe() As String
    Dim r As Item
    With r
        .x = 10
        .label = "ok"
        .nums(1) = 4
        .nums(2) = 9
    End With
    Dim arr(1 To 2) As Item
    With arr(2)
        .x = 77
        .label = "two"
        .nums(1) = 5
    End With
    Probe = "8|" & CStr(r.x) & "," & r.label & "," & CStr(r.nums(1)) & "," & CStr(r.nums(2)) & "|" & CStr(arr(2).x) & "," & arr(2).label & "," & CStr(arr(2).nums(1))
End Function
