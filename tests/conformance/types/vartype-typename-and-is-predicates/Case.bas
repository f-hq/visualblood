Attribute VB_Name = "Case"
Option Explicit

Private Function SafeFlag(ByVal v As Variant, ByVal which As Long) As String
    On Error Resume Next
    Err.Clear
    Dim ok As Boolean
    If which = 1 Then ok = IsNumeric(v) Else ok = IsDate(v)
    If Err.Number <> 0 Then
        SafeFlag = "E" & CStr(Err.Number)
    ElseIf ok Then
        SafeFlag = IIf(which = 1, "D", "T")
    Else
        SafeFlag = ""
    End If
    Err.Clear
    On Error GoTo 0
End Function

Private Function Describe(ByVal v As Variant) As String
    Describe = CStr(VarType(v)) & ":" & TypeName(v) & ":" & _
        IIf(IsEmpty(v), "E", "") & IIf(IsNull(v), "N", "") & SafeFlag(v, 1) & _
        SafeFlag(v, 2) & IIf(IsError(v), "X", "") & IIf(IsObject(v), "O", "") & IIf(IsArray(v), "A", "")
End Function

Public Function Probe() As String
    Dim c As New Collection
    Dim o As Object: Set o = Nothing
    Dim parts(1 To 9) As String
    parts(1) = Describe(Empty)
    parts(2) = Describe(Null)
    parts(3) = Describe(True)
    parts(4) = Describe(CByte(7))
    parts(5) = Describe("1.5e2")
    parts(6) = Describe(DateSerial(2024, 5, 6))
    parts(7) = Describe(CVErr(2042))
    parts(8) = Describe(o)
    parts(9) = Describe(Array(1, 2))
    Probe = "8|" & Join(parts, "|") & "|" & TypeName(c) & ":" & IsObject(c)
End Function
