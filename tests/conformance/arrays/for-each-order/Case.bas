Attribute VB_Name = "Case"
Option Explicit

Private Function Show(ByVal v As Variant) As String
    If IsArray(v) Then
        Show = CStr(VarType(v)) & "[] "
    ElseIf IsNull(v) Then
        Show = "null "
    Else
        Show = CStr(VarType(v)) & ":" & CStr(v) & " "
    End If
End Function

Private Function Total(a() As Long) As Long
    Dim k As Variant
    For Each k In a
        Total = Total * 2 + k
    Next k
End Function

Public Function Probe() As String
    Dim s As String
    Dim a(1 To 2, 1 To 3) As Long
    Dim c(1, 1, 1) As String
    Dim b() As Long
    Dim k As Variant
    Dim i As Long
    Dim j As Long
    For i = 1 To 2
        For j = 1 To 3
            a(i, j) = i * 10 + j
        Next j
    Next i
    For Each k In a
        s = s & k & " "
    Next k
    For i = 0 To 7
        c(i \ 4, (i \ 2) Mod 2, i Mod 2) = CStr(i)
    Next i
    For Each k In c
        s = s & k
    Next k
    ReDim b(2)
    b(0) = 1: b(1) = 5: b(2) = 9
    s = s & " " & Total(b) & " "
    For Each k In Array(Array(1, 2), "x", 2.5)
        s = s & Show(k)
    Next k
    For Each k In Split("p q")
        s = s & k & "-"
    Next k
    For Each k In Array()
        s = s & "never"
    Next k
    Probe = CStr(VarType(s)) & "|" & s
End Function
