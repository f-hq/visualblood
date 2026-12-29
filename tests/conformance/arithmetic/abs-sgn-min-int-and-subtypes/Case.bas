Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim mi As Integer: mi = -32768
    Dim ml As Long: ml = -2147483647 - 1
    Dim ai As Variant, al As Variant, ei As Long, el As Long
    On Error Resume Next
    Err.Clear: ai = Abs(mi): ei = Err.Number
    Err.Clear: al = Abs(ml): el = Err.Number
    On Error GoTo 0
    Dim ac As Variant: ac = Abs(CCur(-1.25))
    Dim ad As Variant: ad = Abs(CDec("-9.5"))
    Dim ab As Variant: ab = Abs(CByte(5))
    Dim sn As Variant, eSn As Long
    On Error Resume Next
    Err.Clear: sn = Sgn(Null): eSn = Err.Number
    On Error GoTo 0
    Dim sg As String
    sg = Sgn(CByte(0)) & ":" & VarType(Sgn(CByte(5))) & "," & Sgn(CCur(-1.5)) & ":" & VarType(Sgn(CCur(-1.5))) & "," & Sgn(CDec("3.2")) & ":" & VarType(Sgn(CDec("3.2"))) & "," & Sgn(Empty) & ":" & VarType(Sgn(Empty)) & "," & eSn & ":" & IsNull(sn)
    Probe = "8|" & ei & ":" & ai & "," & el & ":" & al & "|" & ac & ":" & VarType(ac) & "," & ad & ":" & VarType(ad) & "," & ab & ":" & VarType(ab) & "|" & sg
End Function
