Attribute VB_Name = "Case"
Option Explicit

Private Enum StepEnum
    NegTwo = -2
    NegOne
    ZeroVal
    PosOne
    FlagA = 1
    FlagB = 4
    FlagAB = FlagA Or FlagB
    AfterAB
End Enum

Public Function Probe() As String
    Probe = "8|" & NegTwo & "," & NegOne & "," & ZeroVal & "," & PosOne & "|" & _
        FlagA & "," & FlagB & "," & FlagAB & "," & AfterAB & "|vt=" & VarType(NegTwo)
End Function
