Attribute VB_Name = "Case"
Option Explicit

Private Function TryTimeErr(ByVal v As Variant) As Long
    On Error Resume Next
    Dim t As Variant
    t = TimeValue(v)
    TryTimeErr = Err.Number
    Err.Clear
End Function

Private Function TryDateErr(ByVal v As Variant) As Long
    On Error Resume Next
    Dim d As Variant
    d = DateValue(v)
    TryDateErr = Err.Number
    Err.Clear
End Function

Public Function Probe() As String
    Dim tv1 As Date, tv2 As Date, tv3 As Date, tv4 As Date
    Dim dv1 As Date, dv2 As Date, dv3 As Date
    tv1 = TimeValue("13:30:00")
    tv2 = TimeValue("6:00 AM")
    tv3 = TimeValue("2026-01-01 18:00:00")
    tv4 = TimeValue(CDate(-1.25))
    dv1 = DateValue("2026-01-02")
    dv2 = DateValue("2026-01-02 18:00:00")
    dv3 = DateValue(CDate(-1.25))
    Probe = "8|" & VarType(TimeValue("12:00")) & "," & CDbl(tv1) & "," & CDbl(tv2) & "," & CDbl(tv3) & "," & CDbl(tv4) & _
            "," & VarType(DateValue("2026-01-02")) & "," & CDbl(dv1) & "," & CDbl(dv2) & "," & CDbl(dv3) & _
            "," & TryTimeErr(Null) & "," & TryTimeErr("nope") & "," & TryTimeErr(123) & _
            "," & TryDateErr(Null) & "," & TryDateErr("nope") & "," & TryDateErr(123)
End Function
