Attribute VB_Name = "Case"
Option Explicit
Private Function Flags(ByVal v As Variant) As String
    Dim numFlag As String, dateFlag As String
    If IsObject(v) Then
        numFlag = "O"
        dateFlag = "O"
    Else
        numFlag = CStr(CInt(IsNumeric(v)))
        dateFlag = CStr(CInt(IsDate(v)))
    End If
    Flags = CStr(CInt(IsEmpty(v))) & CStr(CInt(IsNull(v))) & numFlag & _
            dateFlag & CStr(CInt(IsArray(v))) & CStr(CInt(IsObject(v))) & _
            CStr(CInt(IsError(v)))
End Function

Public Function Probe() As String
    Dim e As Variant, o As Object, a As Variant
    Set o = Nothing
    a = Array(1, 2)
    Probe = "8|" & Flags(e) & "|" & Flags(Null) & "|" & Flags("") & "|" & _
            Flags(" 42.5 ") & "|" & Flags("&H10") & "|" & Flags("2024-01-15") & "|" & _
            Flags(CVErr(2042)) & "|" & Flags(o) & "|" & Flags(a) & "|" & _
            Flags(CDec("12.34")) & "|" & Flags(True)
End Function
