Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim alpha As String: alpha = ChrW(945)
    Dim euro As String: euro = ChrW(&H20AC)
    Dim nul As String: nul = "a" & Chr$(0) & "b"
    Dim negW As Long: negW = AscW(ChrW(-1))
    Dim eEmpty As Long
    On Error Resume Next
    Dim x As Long: x = Asc("")
    eEmpty = Err.Number: Err.Clear
    On Error GoTo 0
    Probe = "8|" & AscW(alpha) & "|" & AscW(euro) & "|" & Len(nul) & ":" & Asc(Mid$(nul, 2, 1)) & "|" & negW & "|e=" & eEmpty
End Function
