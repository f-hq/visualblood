Attribute VB_Name = "Case"
Option Explicit

Private Const SIZE As Long = 3
Private Const LAST As Long = SIZE + 1

Private Function Inner() As Long
    Const SIZE As Long = 10 * LAST
    Inner = SIZE
End Function

Public Function Probe() As String
    Dim items(1 To LAST) As Long
    Dim i As Long
    Dim s As String
    For i = LAST To 1 Step -SIZE
        items(i) = i
        s = s & CStr(i) & " "
    Next
    Select Case 4
        Case SIZE: s = s & "size "
        Case LAST: s = s & "last "
    End Select
    s = s & CStr(Inner()) & " " & CStr(SIZE) & " " & CStr(UBound(items))
    Probe = CStr(VarType(s)) & "|" & s
End Function
