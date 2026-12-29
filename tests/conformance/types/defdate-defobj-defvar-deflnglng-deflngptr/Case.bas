Attribute VB_Name = "Case"
Option Explicit
DefDate A
DefObj B
DefVar C
DefLngLng D
DefLngPtr E
DefSng F

Public Function Probe() As String
    Dim aVal, bVal, cVal, dVal, eVal, fVal
    Probe = "8|" & TypeName(aVal) & ":" & VarType(aVal) & "|" & TypeName(bVal) & ":" & VarType(bVal) & "|" & TypeName(cVal) & ":" & VarType(cVal) & "|" & TypeName(dVal) & ":" & VarType(dVal) & "|" & TypeName(eVal) & ":" & VarType(eVal) & "|" & TypeName(fVal) & ":" & VarType(fVal)
End Function
