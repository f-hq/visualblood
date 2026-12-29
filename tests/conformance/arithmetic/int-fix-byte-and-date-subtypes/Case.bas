Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim ib As Variant: ib = Int(CByte(5))
    Dim fb As Variant: fb = Fix(CByte(5))
    Dim idt As Variant: idt = Int(#3/15/2024 6:00:00 PM#)
    Dim fdt As Variant: fdt = Fix(#3/15/2024 6:00:00 PM#)
    Dim ie As Variant: ie = Int(Empty)
    Dim inu As Variant: inu = Int(Null)
    Dim ist As Variant: ist = Int("-1.5")
    Dim eMin As Long
    On Error Resume Next
    Dim t As Variant: t = Int(CCur("-922337203685477.5808"))
    eMin = Err.Number: Err.Clear
    On Error GoTo 0
    Probe = "8|b=" & VarType(ib) & ":" & ib & "," & VarType(fb) & ":" & fb & "|dt=" & VarType(idt) & ":" & CLng(idt) & "," & VarType(fdt) & ":" & CLng(fdt) & "|e=" & VarType(ie) & ":" & ie & "|n=" & VarType(inu) & "|s=" & VarType(ist) & ":" & ist & "|emin=" & eMin
End Function
