Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r As VbMsgBoxResult
    Dim c As VbCompareMethod
    Dim s As VbMsgBoxStyle
    Dim t As VbTriState
    Dim w As VbDayOfWeek
    Dim f As VbFirstWeekOfYear
    r = VbMsgBoxResult.vbYes
    c = VbCompareMethod.vbTextCompare
    s = VbMsgBoxStyle.vbYesNo
    t = VbTriState.vbUseDefault
    w = VbDayOfWeek.vbMonday
    f = VbFirstWeekOfYear.vbFirstFourDays
    Dim e As ErrObject
    Set e = Nothing
    Probe = "8|" & VarType(r) & "," & r & "," & c & "," & s & "," & t & "," & w & "," & f & "," & (e Is Nothing)
End Function
