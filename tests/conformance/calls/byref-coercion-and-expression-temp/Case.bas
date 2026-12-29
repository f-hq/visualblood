Attribute VB_Name = "Case"
Option Explicit

Private mProp As Long

Private Property Get PVal() As Long
    PVal = mProp
End Property

Private Sub BumpVar(ByRef v As Variant)
    v = v + 10
End Sub

Public Function Probe() As String
    Const K As Long = 5
    Dim a As Long: a = 1
    Dim b As Long: b = 2
    Dim c As Long: c = 3
    mProp = 4
    BumpVar a
    BumpVar (b)
    BumpVar c + 0
    BumpVar K
    BumpVar PVal
    Probe = "8|" & a & "|" & b & "|" & c & "|" & K & "|" & mProp
End Function
