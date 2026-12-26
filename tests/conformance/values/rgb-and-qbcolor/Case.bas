Attribute VB_Name = "Case"
Option Explicit

Private Function TryRgb(ByVal r As Variant, ByVal g As Variant, ByVal b As Variant) As String
    On Error Resume Next
    Dim v As Variant
    v = RGB(r, g, b)
    If Err.Number <> 0 Then
        TryRgb = "E" & Err.Number
        Err.Clear
    Else
        TryRgb = VarType(v) & ":" & v
    End If
End Function

Private Function TryQb(ByVal c As Variant) As String
    On Error Resume Next
    Dim v As Variant
    v = QBColor(c)
    If Err.Number <> 0 Then
        TryQb = "E" & Err.Number
        Err.Clear
    Else
        TryQb = VarType(v) & ":" & v
    End If
End Function

Public Function Probe() As String
    Dim i As Long
    Dim s As String
    For i = 0 To 15
        If i > 0 Then s = s & ","
        s = s & QBColor(i)
    Next i
    Probe = "8|" & TryRgb(255, 0, 128) & "," & TryRgb(300, 0, 0) & "," & TryRgb(0, 500, 0) & "," & TryRgb(0, 0, 999) & "," & TryRgb(-1, 0, 0) & "," & TryRgb(1.5, 2.5, 3.5) & "," & TryRgb(Empty, 0, 0) & "," & TryRgb(Null, 0, 0) & "|" & VarType(QBColor(0)) & "|" & s & "|" & TryQb(-1) & "," & TryQb(16) & "," & TryQb(Null) & "," & TryQb(Empty)
End Function
