Attribute VB_Name = "Case"
Option Explicit

Private Function OptTest(Optional a As Long = -7, Optional b As String = "hi", Optional c As Variant) As String
    OptTest = a & "," & b & "," & IsMissing(c) & "," & IsEmpty(c)
End Function

Private Sub Bump(ByRef x As Long)
    x = x + 10
End Sub

Public Function Probe() As String
    Dim n As Long: n = 5
    Bump (n)
    Dim afterParen As Long: afterParen = n
    Bump n
    Probe = "8|" & OptTest() & "|" & OptTest(3, , 9) & "|" & afterParen & "," & n
End Function
