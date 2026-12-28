Attribute VB_Name = "Case"
Option Explicit

Private gVal As Long

Private Sub TouchGlobal(ParamArray xs() As Variant)
    gVal = 100
    xs(0) = xs(0) + 1
End Sub

Private Sub AliasTwice(ParamArray xs() As Variant)
    xs(0) = 10
    xs(1) = xs(0) + 5
End Sub

Private Sub ClearObj(ParamArray xs() As Variant)
    Set xs(0) = Nothing
End Sub

Private Sub Bump2D(ByRef v As Long)
    v = v * 3
End Sub

Public Function Probe() As String
    gVal = 1
    TouchGlobal gVal
    Dim afterG As Long: afterG = gVal

    Dim x As Long: x = 1
    AliasTwice x, x

    Dim c As New Collection
    c.Add "hi"
    ClearObj c
    Dim isNoth As Boolean: isNoth = (c Is Nothing)

    Dim a(1 To 2, 1 To 2) As Long
    a(1, 2) = 9
    Bump2D a(1, 2)

    Probe = "8|" & CStr(afterG) & "|" & CStr(x) & "|" & CStr(isNoth) & "|" & CStr(a(1, 2))
End Function
