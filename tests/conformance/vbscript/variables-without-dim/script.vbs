count = 5
Sub Change()
    WScript.Echo count
    count = 6
    inner = 7
    WScript.Echo inner
End Sub
Change
WScript.Echo count, TypeName(inner)
Sub Early()
    WScript.Echo TypeName(later)
    later = "local"
End Sub
Early
WScript.Echo TypeName(later)
later = "global"
Early
WScript.Echo later
Dim late
WScript.Echo TypeName(late), TypeName(nobody)
