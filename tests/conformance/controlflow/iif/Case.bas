Attribute VB_Name = "Case"
Option Explicit

Private mCalls As String

Private Function Show(ByVal v As Variant) As String
    If IsArray(v) Then
        Show = CStr(VarType(v)) & "[] "
    ElseIf IsNull(v) Then
        Show = "null "
    Else
        Show = CStr(VarType(v)) & ":" & CStr(v) & " "
    End If
End Function

Private Function Failure() As String
    Failure = "E" & CStr(Err.Number) & " "
    Err.Clear
End Function


Private Function Note(ByVal n As Long) As Long
    mCalls = mCalls & n
    Note = n
End Function

Public Function Probe() As String
    Dim s As String
    Dim v As Variant
    Dim zero As Long
    Dim c As Collection
    Dim o As Object
    mCalls = ""
    s = Show(IIf(True, 1, "a")) & Show(IIf(0, 1, "b")) & Show(IIf(Null, 1, 2)) & Show(IIf("True", 5, 6)) & Show(IIf(-0.1, 1, 2)) & Show(IIf(Empty, 1, 2))
    s = s & IIf(Note(1) = 2, Note(2), Note(3)) & "," & mCalls & " "
    Set c = New Collection
    c.Add 4
    Set o = IIf(True, c, Nothing)
    s = s & o(1) & CStr(IIf(False, c, Nothing) Is Nothing) & Show(IIf(True, Array(1), 2)) & Show(IIf(True, 200, 1) * 200)
    On Error Resume Next
    v = IIf(True, 1, 1 / zero): s = s & Failure()
    v = IIf("abc", 1, 2): s = s & Failure()
    Probe = CStr(VarType(s)) & "|" & s
End Function
