Attribute VB_Name = "Case"
Option Explicit

Private Enum EFlags560
    eNeg = -2
    eNext
    eZero
    eHex = &H10
    eAfterHex
    eDup = -1
End Enum

Private Function UseEnum(ByVal f As EFlags560) As Long
    UseEnum = f + 100
End Function

Public Function Probe() As String
    Probe = "8|" & eNeg & "|" & eNext & "|" & eZero & "|" & eHex & "|" & eAfterHex & "|" & eDup & "|" & UseEnum(eHex)
End Function
