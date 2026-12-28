Attribute VB_Name = "Case"
Option Explicit

Private Type InnerRec
    Values() As Long
    Label As String
End Type

Private Type MidRec
    Items() As InnerRec
End Type

Private Type OuterRec
    Groups(1 To 2) As MidRec
End Type

Private Sub BumpFirst(ByRef arr() As Long)
    arr(1, 1) = arr(1, 1) + 5
End Sub

Public Function Probe() As String
    Dim root As OuterRec
    ReDim root.Groups(1).Items(0 To 1)
    root.Groups(1).Items(1).Label = "ok"
    ReDim root.Groups(1).Items(1).Values(1 To 2, 1 To 2)
    root.Groups(1).Items(1).Values(1, 1) = 10
    root.Groups(1).Items(1).Values(2, 1) = 42
    ReDim Preserve root.Groups(1).Items(1).Values(1 To 2, 1 To 3)
    root.Groups(1).Items(1).Values(2, 3) = 99
    BumpFirst root.Groups(1).Items(1).Values
    Dim r As String
    r = root.Groups(1).Items(1).Label & "|" & CStr(UBound(root.Groups(1).Items)) & "|" & _
        CStr(UBound(root.Groups(1).Items(1).Values, 2)) & "|" & _
        CStr(root.Groups(1).Items(1).Values(1, 1)) & "," & _
        CStr(root.Groups(1).Items(1).Values(2, 1)) & "," & _
        CStr(root.Groups(1).Items(1).Values(2, 3))
    Erase root.Groups(1).Items(1).Values
    Dim e As Long
    On Error Resume Next
    Err.Clear
    Dim u As Long: u = UBound(root.Groups(1).Items(1).Values)
    e = Err.Number
    On Error GoTo 0
    Probe = "8|" & r & "|erased=" & CStr(e)
End Function
