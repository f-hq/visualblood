Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim c As New Collection
    c.Add "a"
    c.Add "b"
    c.Add "c"

    Dim arr(1 To 2) As Variant
    Dim out As String
    For Each arr(1) In c
        out = out & arr(1) & ","
    Next arr(1)

    Dim nums(1 To 2) As Long
    nums(1) = 10
    nums(2) = 20
    Dim sum As Long
    For Each arr(2) In nums
        sum = sum + arr(2)
    Next arr(2)

    Probe = "8|" & out & IsEmpty(arr(1)) & "|" & sum & "," & IsEmpty(arr(2))
End Function
