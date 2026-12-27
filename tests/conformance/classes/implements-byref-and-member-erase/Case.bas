Attribute VB_Name = "Case"
Option Explicit

Private Type HolderB23
    arr() As Long
End Type

Private Function TakeIface(x As ITagB23) As String
    TakeIface = x.Tag
End Function

Private Function OptEmpty(Optional o As Object = Empty) As Boolean
    OptEmpty = (o Is Nothing)
End Function

Private Function ContainsKey(col As Collection, k As String) As Boolean
    On Error Resume Next
    col (k)
    ContainsKey = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

Public Function Probe() As String
    Dim impl As New TagImplB23
    Dim h As HolderB23
    Dim tmp As Long
    Dim e1 As Boolean, e2 As Boolean
    Dim col As New Collection
    ReDim h.arr(1 To 3)
    h.arr(2) = 42
    Erase h.arr
    On Error Resume Next
    tmp = UBound(h.arr)
    e1 = (Err.Number = 9)
    Err.Clear
    With h
        ReDim .arr(1 To 2)
        Erase .arr
        tmp = UBound(.arr)
        e2 = (Err.Number = 9)
        Err.Clear
    End With
    On Error GoTo 0
    col.Add 10, "ok"
    Probe = "8|" & TakeIface(impl) & "|" & CStr(e1) & "," & CStr(e2) & "|" & CStr(OptEmpty()) & "|" & CStr(ContainsKey(col, "ok")) & "," & CStr(ContainsKey(col, "no"))
End Function
