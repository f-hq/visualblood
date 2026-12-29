Attribute VB_Name = "Case"
Option Explicit

Private Sub BumpLong(ByRef x As Long)
    x = x + 10
End Sub

Private Sub BumpVar(ByRef v As Variant)
    v = v + 10
End Sub

Public Function Probe() As String
    Dim i As Integer: i = 5
    Dim l As Long: l = 5
    Dim lp As Long: lp = 5
    Dim v As Variant: v = CInt(5)
    Dim v2 As Variant: v2 = 5&
    BumpLong (i)
    BumpLong l
    BumpLong (lp)
    BumpLong (v)
    BumpVar v2
    BumpVar i
    Probe = "8|" & i & "," & l & "," & lp & "," & v & ":" & VarType(v) & "," & v2 & ":" & VarType(v2)
End Function
