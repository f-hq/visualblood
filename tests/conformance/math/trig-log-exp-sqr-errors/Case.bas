Attribute VB_Name = "Case"
Option Explicit
Private Function ErrOf(ByVal mode As Long) As Long
    Dim x As Double
    On Error Resume Next
    Err.Clear
    Select Case mode
        Case 1: x = Sqr(-1)
        Case 2: x = Log(0)
        Case 3: x = Log(-2)
        Case 4: x = Exp(800)
    End Select
    ErrOf = Err.Number
End Function

Public Function Probe() As String
    Dim parts As String
    parts = CStr(Abs(-7)) & "," & CStr(Sgn(-9)) & "," & CStr(Sgn(0)) & "," & CStr(Sgn(4)) & "," & _
            CStr(Sqr(9)) & "," & CStr(Round(Exp(1), 6)) & "," & CStr(Round(Log(Exp(2)), 6)) & "," & _
            CStr(Round(Sin(0), 6)) & "," & CStr(Round(Cos(0), 6)) & "," & CStr(Round(Tan(0), 6)) & "," & _
            CStr(Round(Atn(1) * 4, 6)) & "|" & _
            CStr(ErrOf(1)) & "," & CStr(ErrOf(2)) & "," & CStr(ErrOf(3)) & "," & CStr(ErrOf(4))
    Probe = "8|" & parts
End Function
