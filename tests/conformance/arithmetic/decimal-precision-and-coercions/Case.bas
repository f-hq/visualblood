Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim big As Variant: big = CDec("1000000000000000000000000000") + CDec(1)
    Dim sc As Variant: sc = CDec("1.20") + CDec("2.30")
    Dim prodD As Variant: prodD = CDec(2) * 3.5#
    Dim prodC As Variant: prodC = CDec(2) * CDec(3.5)
    Dim q As Variant: q = CDec(1) / CDec(8)
    Dim t As Variant: t = CDec(True)
    Dim eOv As Long
    On Error Resume Next
    Err.Clear
    Dim ov As Variant: ov = CDec("79228162514264337593543950335") + CDec(1)
    eOv = Err.Number
    On Error GoTo 0
    Probe = "8|" & CStr(big) & "|" & CStr(sc) & "|" & VarType(prodD) & ":" & prodD & "|" & VarType(prodC) & ":" & prodC & "|" & VarType(q) & ":" & q & "|" & VarType(t) & ":" & t & "|ov=" & eOv
End Function
