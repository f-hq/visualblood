Attribute VB_Name = "Case"
Option Explicit

Private Enum E2
    Z = 5
End Enum

Private Const C2 = Z + 3

Private Enum E1
    A = C2 * 2
    B
End Enum

Private Const C1 = A + 1

Public Function Probe() As String
    Probe = "8|" & CStr(C1) & "," & CStr(E1.A) & "," & CStr(E1.B) & "," & CStr(C2) & "," & CStr(E2.Z)
End Function
