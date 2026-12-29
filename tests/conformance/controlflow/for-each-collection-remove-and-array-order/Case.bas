Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a(1 To 2, 1 To 3) As Long
    a(1, 1) = 1: a(1, 2) = 2: a(1, 3) = 3
    a(2, 1) = 4: a(2, 2) = 5: a(2, 3) = 6
    Dim v As Variant, s1 As String
    For Each v In a
        If Len(s1) > 0 Then s1 = s1 & ","
        s1 = s1 & CStr(v)
    Next v
    Dim col As New Collection
    col.Add "x": col.Add "y": col.Add "z"
    Dim s2 As String
    For Each v In col
        If Len(s2) > 0 Then s2 = s2 & ","
        s2 = s2 & CStr(v)
        If CStr(v) = "y" Then col.Remove 2
    Next v
    Probe = "8|" & s1 & "|" & s2 & "|rem=" & col.Count
End Function
