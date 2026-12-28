Attribute VB_Name = "Case"
Option Explicit

Private gCalls As Long

Private Function NextIdx() As Long
    gCalls = gCalls + 1
    NextIdx = 1
End Function

Public Function Probe() As String
    Dim arr(1 To 2) As String
    Dim parts(1 To 3) As String
    arr(1) = "abcd"

    gCalls = 0
    Mid$(arr(NextIdx()), 2, 1) = "Z"
    parts(1) = arr(1) & ":" & gCalls

    gCalls = 0
    LSet arr(NextIdx()) = "XY"
    parts(2) = arr(1) & ":" & gCalls

    gCalls = 0
    RSet arr(NextIdx()) = "Q"
    parts(3) = arr(1) & ":" & gCalls

    Probe = "8|" & Join(parts, "|")
End Function
