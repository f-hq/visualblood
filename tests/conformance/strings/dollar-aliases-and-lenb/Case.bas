Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim g As String
    Dim nInt As Integer
    Dim nLng As Long
    g = ChrW(&H3B1) & ChrW(&H3B2)
    nInt = 123
    nLng = 123
    Probe = "8|" & Replace$("ab", "a", "x") & "," & _
        Join$(Array("a", "b"), "-") & "," & _
        MonthName$(2, True) & "," & _
        WeekdayName$(1, True) & "," & _
        CStr(LenB("abc")) & "," & _
        CStr(LenB(g)) & "," & _
        CStr(IsNull(LenB(Null))) & "," & _
        CStr(LenB(nInt)) & "," & _
        CStr(LenB(nLng))
End Function
