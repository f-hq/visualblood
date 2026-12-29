Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim fl(1 To 2) As Long: fl(1) = 7
    Dim fs(1 To 2) As String: fs(1) = "abc"
    Dim fv(1 To 2) As Variant: fv(1) = 99
    Dim fo(1 To 2) As Object: Set fo(1) = New Collection
    Erase fl, fs, fv, fo
    Dim dl() As Long: ReDim dl(1 To 2): dl(1) = 5
    Erase dl
    Dim e As Long
    On Error Resume Next
    Dim u As Long: u = UBound(dl)
    e = Err.Number: Err.Clear
    On Error GoTo 0
    Probe = "8|" & fl(1) & "|" & Len(fs(1)) & "|" & IsEmpty(fv(1)) & "|" & (fo(1) Is Nothing) & "|e=" & e
End Function
