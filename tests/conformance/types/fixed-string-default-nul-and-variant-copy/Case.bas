Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim fresh As String * 4
    Dim initCode As Long: initCode = Asc(Left$(fresh, 1))
    Dim s As String * 6
    s = "hi"
    Dim v As Variant: v = s
    Dim a As String: a = initCode & ":" & Len(fresh) & "|[" & s & "]:" & Len(v) & ":" & VarType(v)
    s = "123456789"
    Dim b As String: b = "[" & s & "]"
    s = ""
    b = b & "|[" & s & "]:" & Asc(Left$(s, 1))
    Probe = "8|" & a & "||" & b
End Function
