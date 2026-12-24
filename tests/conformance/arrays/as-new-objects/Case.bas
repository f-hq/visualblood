Attribute VB_Name = "Case"
Option Explicit

Public partLog As String
Private kept(1) As New Part

Private Function Failure() As String
    Failure = "E" & CStr(Err.Number) & " "
    Err.Clear
End Function

Private Function CountIn(ByRef items As Collection) As String
    CountIn = CStr(items Is Nothing) & items.Count & " "
End Function

Private Function KindOf(ByRef item As Variant) As String
    KindOf = TypeName(item) & " "
End Function

Private Function Lists() As String
    Dim s As String
    Dim a(1 To 2) As New Collection
    Dim d() As New Collection
    Dim m(1, 1) As New Collection
    Dim i As Long
    a(1).Add 5
    s = a(1).Count & a(1)(1) & TypeName(a(1)) & CStr(a(2) Is Nothing) & a(2).Count & " "
    Set a(1) = Nothing
    s = s & CStr(a(1) Is Nothing) & a(1).Count & TypeName(a) & VarType(a) & " "
    i = 2
    With a(i)
        .Add 1
        .Add 2
        s = s & .Count
    End With
    s = s & a(i)(2) & a(i).Item(1) & CountIn(a(1)) & KindOf(a(2))
    Erase a
    s = s & a(1).Count & a(2).Count & " "
    m(1, 0).Add 9
    s = s & m(1, 0).Count & m(0, 0).Count & CStr(m(0, 1) Is m(0, 1)) & " "
    ReDim d(1 To 2)
    d(1).Add 3
    ReDim Preserve d(1 To 3)
    s = s & d(1).Count & d(3).Count
    ReDim d(1 To 2)
    s = s & d(1).Count & " "
    On Error Resume Next
    s = s & a(5).Count: s = s & Failure()
    Erase d
    s = s & d(1).Count: s = s & Failure()
    Lists = s
End Function

Public Function Probe() As String
    Dim s As String
    Dim a(1 To 3) As New Part
    Dim b(1 To 2) As New Part
    Dim k As Variant
    Dim v As Variant
    Dim x As Part
    partLog = ""
    a(2).N = 7
    s = partLog & a(2).N & a(3).N & partLog & " "
    Set a(2) = Nothing
    s = s & partLog & " " & a(2).N & partLog & " "
    Erase a
    s = s & partLog & " "
    a(1).N = 4
    Set a(1) = a(3)
    s = s & partLog & CStr(a(1) Is a(3)) & " "
    partLog = ""
    For Each k In b
        s = s & TypeName(k) & CStr(k Is Nothing) & ","
    Next k
    Set x = b(1)
    s = s & partLog & CStr(x Is Nothing) & CStr(x Is b(1)) & " "
    v = b
    s = s & TypeName(v) & TypeName(v(1)) & CStr(v(2) Is Nothing) & CStr(IsObject(b(2))) & partLog & " "
    kept(1).N = 3
    s = s & kept(1).N & kept(0).N
    Set kept(1) = Nothing
    s = s & kept(1).N & " " & Lists()
    Probe = CStr(VarType(s)) & "|" & s
End Function
