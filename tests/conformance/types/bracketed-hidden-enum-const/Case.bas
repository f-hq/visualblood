Attribute VB_Name = "Case"
Option Explicit

Private Enum PtrConst
    [_Win64] = -1
    [_PtrSize] = 8
End Enum

Private Enum KnownId
    [_minKf] = 1
    [_maxKf] = 3
End Enum

Private Enum Dup1
    [_First] = 10
End Enum

Private Enum Dup2
    [_First] = 20
End Enum

Private Const Win64Val As Integer = [_Win64]
Private Const HalfPtr As Long = [_PtrSize] \ 4&

Public Function Probe() As String
    Static items([_minKf] To [_maxKf]) As String
    items([_minKf]) = "a"
    items([_maxKf]) = "c"
    Probe = "8|" & Win64Val & "," & HalfPtr & "," & items(1) & items(3) & "," & Dup1.[_First] & "," & Dup2.[_First]
End Function
