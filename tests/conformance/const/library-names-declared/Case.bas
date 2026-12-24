Attribute VB_Name = "Case"

Private vbNo As String
Private Const vbCancel As Long = 77
Private Rnd As Long

Private Function Kill(ByVal n As Long) As Long
    Kill = n + 1
End Function

Private Function Twice(vbYes As Variant) As Variant
    Twice = vbYes * 2
End Function

Private Function Counted() As Long
    Static Timer As Long
    Timer = Timer + 1
    Counted = Timer
End Function

Public Function Probe() As String
    Dim s As String
    Dim Choose, Switch, FreeFile, Command, Now
    Const vbOK = "mine"
    vbNo = "module"
    Rnd = 12
    Choose = 1: Switch = 2: FreeFile = 3: Command = 4: Now = 5
    s = vbNo & CStr(vbCancel) & vbOK & CStr(Rnd) & " " & CStr(Choose) & CStr(Switch) & CStr(FreeFile) & CStr(Command) & CStr(Now) & " "
    s = s & CStr(Kill(4)) & CStr(Twice(4)) & CStr(Counted()) & CStr(Counted()) & " "
    s = s & CStr(VBA.vbNo) & CStr(VBA.vbOK) & CStr(vbRetry) & " "
    s = s & CStr(VarType(vbYess)) & "[" & vbYess & "]"
    Probe = CStr(VarType(s)) & "|" & s
End Function
