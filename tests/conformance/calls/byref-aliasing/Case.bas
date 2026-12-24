Attribute VB_Name = "Case"
Option Explicit

Private g(1 To 3) As Long
Private grown() As Long
Private word As String

Private Sub Bump(n As Long, ByVal by As Long)
    n = (n * 3 + by) Mod 65521
End Sub

Private Sub Both(a As Long, b As Long)
    a = a + 1
    b = b * 10
    a = a + b
End Sub

Private Sub Halve(x As Double, ok As Boolean, i As Integer)
    x = x / 2
    ok = Not ok
    i = i + 1
End Sub

Private Sub Tail(t As String, ByVal more As String)
    t = t & more
    If t > "b" And Len(t) < 9 Then t = Left$(t, 2) & Mid$(t, 2, 1) & Right$(t, 1)
End Sub

Private Sub Raise1(v As Variant)
    v = v + 1
End Sub

Private Sub Through(a() As Long, ByVal i As Long)
    a(i) = a(i) + 1
    Bump a(i), i
End Sub

Private Function Digits(ByVal t As String) As Long
    Dim i As Long
    Dim c As String
    For i = 1 To Len(t)
        c = Mid$(t, i, 1)
        If c >= "0" And c <= "9" Then Digits = (Digits * 2 + CLng(c)) Mod 9973
    Next i
End Function

Private Function Down(ByVal n As Long, total As Long) As Long
    total = total + n
    If n > 0 Then Down = Down(n - 1, total) + 1
End Function

Public Function Probe() As String
    Dim s As String
    Dim n As Long
    Dim x As Double
    Dim ok As Boolean
    Dim i As Integer
    Dim t As String
    Dim v As Variant
    Dim parts(1) As String
    Dim d(1) As Double
    n = 5
    Bump n, 2: Bump (n), 7: Bump g(2), 9: Bump g(2), 1
    s = n & "," & g(2) & " "
    n = 1: Both n, n: Both g(1), g(1): Both g(1), g(3)
    s = s & n & "," & g(1) & "," & g(3) & " "
    x = 5: Halve x, ok, i: d(1) = 3: Halve d(1), ok, i: Halve d(0), ok, i
    s = s & x & CStr(ok) & i & "," & d(1) & " "
    t = "xy": Tail t, "z": Tail parts(1), "q": Tail parts(1), "éw": Tail word, t: Tail (t), "no"
    s = s & t & "," & parts(1) & "," & word & " "
    Raise1 v: Raise1 n: Raise1 d(1): v = 32767: Raise1 v
    s = s & v & VarType(v) & "," & n & "," & d(1) & " "
    ReDim grown(2)
    Through grown, 2: Through g, 3
    s = s & grown(2) & "," & g(3) & " "
    s = s & Digits("a1b22-9") & "," & Digits(String$(300, "7") & "x") Mod 1000 & "," & Down(10, n) & "," & n & " "
    t = String$(299, "a"): Tail t, "b": Tail t, "c": s = s & Len(t) & Mid$(t, 300, 1) & Right$(t, 2) & Mid$(t, 302, 1) & "."
    t = t & ChrW(233): s = s & Len(t) & CStr(Mid$(t, 302, 1) = ChrW(233)) & CStr(t > String$(301, "a"))
    On Error Resume Next
    Bump g(4), 1: s = s & " " & Err.Number: Err.Clear
    n = 2147483647: Bump n, 1: s = s & " " & Err.Number & "," & n: Err.Clear
    n = CLng("x"): s = s & " " & Err.Number: Err.Clear
    n = CLng("99999999999"): s = s & " " & Err.Number & " " & CLng(" -7 ") & CLng("2.5") & CInt("12")
    Probe = CStr(VarType(s)) & "|" & s
End Function
