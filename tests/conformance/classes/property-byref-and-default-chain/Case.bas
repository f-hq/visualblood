Attribute VB_Name = "Case"
Option Explicit

Private Sub Bump(ByRef v As Long)
    v = v + 10
End Sub

Public Function Probe() As String
    Dim b As New BoxProp
    b.Val = 5
    Bump b.Val
    Dim afterProp As Long: afterProp = b.Val
    b.PublicNum = 7
    Bump b.PublicNum
    Probe = "8|" & CStr(afterProp) & "|" & CStr(b.PublicNum) & "|" & CStr(b)
End Function
