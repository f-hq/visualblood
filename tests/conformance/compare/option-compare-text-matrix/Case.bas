Attribute VB_Name = "Case"
Option Explicit
Option Compare Text

Public Function Probe() As String
    Dim eq1 As Boolean: eq1 = ("AbC" = "abc")
    Dim lt1 As Boolean: lt1 = ("abc" < "ABD")
    Dim gt1 As Boolean: gt1 = ("b" > "A")
    Dim p1 As Long: p1 = InStr("Hello World", "world")
    Dim p2 As Long: p2 = InStrRev("aBaBa", "b")
    Dim rep As String: rep = Replace("FooBarFOO", "foo", "X")
    Dim sp As Variant: sp = Split("aXbxc", "x")
    Dim flt As Variant: flt = Filter(Array("Cat", "dog", "CAR"), "ca")
    Dim sc As Long: sc = StrComp("Alpha", "alpha")
    Dim lk As Boolean: lk = ("Hello" Like "h*O")
    Dim sw As String
    Select Case "BETA"
        Case "alpha": sw = "A"
        Case "beta": sw = "B"
        Case Else: sw = "Z"
    End Select
    Probe = "8|" & CStr(eq1) & "," & CStr(lt1) & "," & CStr(gt1) & "|" & CStr(p1) & "," & CStr(p2) & "|" & rep & "|" & Join(sp, "/") & "|" & Join(flt, "/") & "|" & CStr(sc) & "," & CStr(lk) & "," & sw
End Function
