Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim a As Long, b As Long
    a = &H00FF00FF&: b = &H0F0F0F0F&
    Probe = "8|" & Hex$(a And b) & "|" & Hex$(a Or b) & "|" & Hex$(a Xor b) & "|" & _
        CStr(Not 0&) & "," & CStr(Not -1&) & "|" & CStr(6& Imp 3&) & "," & CStr(6& Eqv 3&) & "|" & _
        Hex$(&H80000000 And &HF0000000)
End Function
