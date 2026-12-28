Attribute VB_Name = "Case"
Option Explicit

Private Type BoxRec
    c As Collection
    nums(1 To 3) As Long
End Type

Private Type HolderRec
    k(1 To 2) As BoxRec
End Type

Public Function Probe() As String
    Dim x As HolderRec, y As HolderRec
    Set x.k(1).c = New Collection
    x.k(1).c.Add "mine"
    y = x
    Set y.k(1).c = Nothing
    Dim other As New Collection
    other.Add "other"
    other.Add "two"
    Dim kept As String
    kept = CStr(x.k(1).c.Count) & ":" & CStr(x.k(1).c(1))

    x.k(1).nums(1) = 42
    x.k(1).nums(3) = 99
    Erase x.k(1).nums
    Dim afterErase As String
    afterErase = CStr(LBound(x.k(1).nums)) & ".." & CStr(UBound(x.k(1).nums)) & ":" & CStr(x.k(1).nums(1)) & "," & CStr(x.k(1).nums(3))

    Dim dyn() As BoxRec
    ReDim dyn(1 To 3)
    Set dyn(1).c = New Collection: dyn(1).c.Add "a"
    Set dyn(3).c = New Collection: dyn(3).c.Add "z"
    ReDim Preserve dyn(1 To 1)
    Probe = "8|" & kept & "|" & afterErase & "|" & CStr(dyn(1).c(1)) & ":" & CStr(UBound(dyn))
End Function
