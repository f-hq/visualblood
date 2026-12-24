Attribute VB_Name = "Case"
Option Explicit

Private Function Seen(Optional v As Variant) As String
    Seen = CStr(IsMissing(v)) & VarType(v) & CStr(IsError(v))
End Function

Private Function PassOn(Optional v As Variant) As String
    PassOn = Seen(v) & CStr(IsMissing(v))
End Function

Private Function Others(Optional ByVal n As Long, Optional ByVal s As String, Optional ByVal d As Variant = 3) As String
    Others = CStr(IsMissing(n)) & CStr(IsMissing(s)) & CStr(IsMissing(d))
End Function

Private Function Fill(Optional v As Variant) As String
    If IsMissing(v) Then v = "filled"
    Fill = v & CStr(IsMissing(v))
End Function

Private Function Text(Optional v As Variant) As String
    Text = CStr(v) & TypeName(v)
End Function

Public Function Probe() As String
    Dim s As String
    Dim v As Variant
    s = Seen() & " " & Seen(1) & " " & Seen(v) & " " & Seen(Null) & " " & Seen("") & " "
    s = s & PassOn() & " " & PassOn(2) & " " & Others() & " " & Fill() & " " & Fill(5) & " " & Text()
    v = 5
    s = s & " " & CStr(IsMissing(v)) & CStr(IsMissing(5)) & CStr(IsMissing(CVErr(448)))
    Probe = CStr(VarType(s)) & "|" & s
End Function
