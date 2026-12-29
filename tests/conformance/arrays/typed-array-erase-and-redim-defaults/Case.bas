Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim arrS(1 To 2) As Single
    Dim aC(1 To 2) As Currency
    Dim aD(1 To 2) As Date
    Dim aB(1 To 2) As Byte
    Dim aF(1 To 2) As String * 3
    arrS(1) = 3.5!: aC(1) = 4.25@: aD(1) = DateSerial(2024, 5, 6): aB(1) = 99: aF(1) = "xyz"
    Erase arrS, aC, aD, aB, aF
    Probe = "8|" & CStr(arrS(1)) & "|" & CStr(aC(1)) & "|" & Year(aD(1)) & "-" & Month(aD(1)) & "-" & Day(aD(1)) & "|" & CStr(aB(1)) & "|[" & aF(1) & "]"
End Function
