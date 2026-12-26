Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r As String
    r = MonthName(1) & "," & MonthName(12, True) & "," & MonthName(2, False)
    r = r & "|" & WeekdayName(1) & "," & WeekdayName(1, True, vbMonday) & "," & WeekdayName(7, True)

    On Error Resume Next
    Dim s As String
    Err.Clear
    s = MonthName(0)
    r = r & "|M0=" & Err.Number
    Err.Clear
    s = MonthName(13)
    r = r & "|M13=" & Err.Number
    Err.Clear
    s = MonthName(Null)
    r = r & "|MN=" & Err.Number
    Err.Clear
    s = WeekdayName(8)
    r = r & "|W8=" & Err.Number
    On Error GoTo 0

    Probe = VarType(MonthName(1)) & "|" & r
End Function
