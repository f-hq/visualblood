Attribute VB_Name = "Case"
Option Explicit

Private Function Triple(ByVal n As Long) As Long
    Triple = n * 30
End Function

Public Function Probe() As String
    VBAProject.ProjQualVar = 4
    Dim a As Long: a = Triple(2)
    Dim b As Long: b = VBAProject.ProjQualHelper.Triple(2)
    Dim c As Long: c = VBAProject.Triple(2)
    Probe = "8|" & a & "|" & b & "|" & c & "|" & VBAProject.ProjQualVar
End Function
