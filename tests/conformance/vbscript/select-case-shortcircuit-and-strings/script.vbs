Option Explicit
Dim hits
Function Tick(v)
    hits = hits + 1
    Tick = v
End Function
Function Pick(x)
    Select Case Tick(x)
        Case "a", "b"
            Pick = "ab"
        Case Tick("c"), "d"
            Pick = "cd"
        Case Else
            Pick = "other"
    End Select
End Function
hits = 0: WScript.Echo Pick("a") & "," & hits
hits = 0: WScript.Echo Pick("c") & "," & hits
hits = 0: WScript.Echo Pick("z") & "," & hits
