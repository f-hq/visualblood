Option Explicit
Dim ib, fb, idt, fdt, ie, inu
ib = Int(CByte(5))
fb = Fix(CByte(5))
idt = Int(DateSerial(2024, 3, 15) + TimeSerial(18, 0, 0))
fdt = Fix(DateSerial(2024, 3, 15) + TimeSerial(18, 0, 0))
ie = Int(Empty)
inu = Int(Null)
WScript.Echo VarType(ib) & ":" & ib & "," & VarType(fb) & ":" & fb & "|" & VarType(idt) & ":" & CLng(idt) & "," & VarType(fdt) & ":" & CLng(fdt) & "|" & VarType(ie) & ":" & ie & "|" & VarType(inu)
