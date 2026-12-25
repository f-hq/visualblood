Attribute VB_Name = "Case"
Option Explicit

Private Function Größe(ByVal café As Long) As Long
    Größe = café * 2
End Function

Public Function Probe() As String
    Dim résumé As Long
    Dim Änderung As Long
    résumé = 15
    Änderung = 7
    Probe = "8|" & Größe(résumé) & "," & (Größe(3) + Änderung)
End Function
