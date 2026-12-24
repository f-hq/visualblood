Attribute VB_Name = "Case"
Option Explicit

Public callOrder As String

Private Function D(ByVal num As Long) As Double
    callOrder = callOrder & num
    D = num
End Function

Private Function L(ByVal num As Long) As Long
    callOrder = callOrder & num
    L = num
End Function

Private Function G(ByVal num As Long) As Single
    callOrder = callOrder & num
    G = num
End Function

Private Function B(ByVal num As Long) As Boolean
    callOrder = callOrder & num
    B = num
End Function

Private Function V(ByVal num As Long) As Variant
    callOrder = callOrder & num
    V = num
End Function

Private Function T(ByVal num As Long) As String
    callOrder = callOrder & num
    T = num
End Function

Private Function Mx(ByVal v As Double, ByVal w As Double) As Double
    callOrder = callOrder & "m"
    Mx = v + w
End Function

Private Function M3(ByVal v As Long, ByVal w As Double, ByVal k As Long) As Long
    callOrder = callOrder & "t"
    M3 = v
End Function

Private Function Gx(ByRef v As Double) As Double
    callOrder = callOrder & "g"
End Function

Private Function Raised(ByRef v As Double) As Double
    v = v + 10
    Raised = 1
End Function

Private Function RaisedLong(ByRef v As Long) As Long
    v = v + 10
    RaisedLong = 1
End Function

Private Function Pick(ByVal v As Long) As Teller
    callOrder = callOrder & v
    Set Pick = New Teller
End Function

Private Sub Take(ByVal v As Double)
End Sub

Private Sub TakeRef(ByRef v As Double)
End Sub

Private Function Part0() As String
    Dim z As Variant
    Dim x As Double
    Dim a(9) As Double
    Dim b1 As Teller
    Dim late As Object
    Set b1 = New Teller
    Set late = b1
    x = 2
    callOrder = "": z = D(1) + D(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = L(1) + L(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = V(1) + V(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = D(1) + L(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = L(1) + D(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = V(1) + D(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = D(1) + V(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = D(1) + D(2) * D(3): Part0 = Part0 & callOrder & " "
    callOrder = "": z = D(1) * D(2) + D(3) * D(4): Part0 = Part0 & callOrder & " "
    callOrder = "": z = D(1) + D(2) + D(3) + D(4): Part0 = Part0 & callOrder & " "
    callOrder = "": z = D(1) & D(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = (D(1) + D(2)) & (D(3) + D(4)): Part0 = Part0 & callOrder & " "
    callOrder = "": z = D(1) = D(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = D(1) = L(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = L(1) = L(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = Sqr(D(1)) * Cos(D(2)): Part0 = Part0 & callOrder & " "
    callOrder = "": z = Mx(D(1) + D(2), D(3) + D(4)): Part0 = Part0 & callOrder & " "
    callOrder = "": z = L(1) & (D(2) + D(3)): Part0 = Part0 & callOrder & " "
    callOrder = "": z = -D(1) + D(2): Part0 = Part0 & callOrder & " "
    callOrder = "": z = CDbl(L(1)) + CDbl(L(2)): Part0 = Part0 & callOrder & " "
    callOrder = "": z = (D(1) < D(2)) And (D(3) < D(4)): Part0 = Part0 & callOrder & " "
    callOrder = "": z = G(1) + G(2): Part0 = Part0 & callOrder & " "
End Function

Private Function Part1() As String
    Dim z As Variant
    Dim x As Double
    Dim a(9) As Double
    Dim b1 As Teller
    Dim late As Object
    Set b1 = New Teller
    Set late = b1
    x = 2
    callOrder = "": z = L(1) + L(2) * D(3): Part1 = Part1 & callOrder & " "
    callOrder = "": z = L(1) * D(2) + L(3): Part1 = Part1 & callOrder & " "
    callOrder = "": z = D(1) \ D(2): Part1 = Part1 & callOrder & " "
    callOrder = "": z = D(1) Mod D(2): Part1 = Part1 & callOrder & " "
    callOrder = "": z = D(1) ^ D(2): Part1 = Part1 & callOrder & " "
    callOrder = "": z = L(1) / L(2): Part1 = Part1 & callOrder & " "
    callOrder = "": z = L(1) - L(2) / L(3): Part1 = Part1 & callOrder & " "
    callOrder = "": z = T(1) & T(2): Part1 = Part1 & callOrder & " "
    callOrder = "": z = T(1) = T(2): Part1 = Part1 & callOrder & " "
    callOrder = "": z = Mx(D(1), D(2)): Part1 = Part1 & callOrder & " "
    callOrder = "": z = Mx(L(1) + L(2), D(3) + D(4)) + D(5): Part1 = Part1 & callOrder & " "
    callOrder = "": z = D(1) + Mx(D(2), D(3)): Part1 = Part1 & callOrder & " "
    callOrder = "": z = x + D(1) + D(2): Part1 = Part1 & callOrder & " "
    callOrder = "": z = D(1) + x * D(2): Part1 = Part1 & callOrder & " "
    callOrder = "": z = Int(D(1)) + Int(D(2)): Part1 = Part1 & callOrder & " "
    callOrder = "": z = Round(D(1)) + Round(D(2)): Part1 = Part1 & callOrder & " "
    callOrder = "": z = Log(D(1)) + L(2): Part1 = Part1 & callOrder & " "
    callOrder = "": z = Len(T(1)) + D(2): Part1 = Part1 & callOrder & " "
    callOrder = "": z = a(L(1)) + a(L(2)): Part1 = Part1 & callOrder & " "
    callOrder = "": z = B(1) + D(2): Part1 = Part1 & callOrder & " "
    callOrder = "": z = D(2) + B(1): Part1 = Part1 & callOrder & " "
    callOrder = "": z = D(1) / D(2) / D(3): Part1 = Part1 & callOrder & " "
End Function

Private Function Part2() As String
    Dim z As Variant
    Dim x As Double
    Dim a(9) As Double
    Dim b1 As Teller
    Dim late As Object
    Set b1 = New Teller
    Set late = b1
    x = 2
    callOrder = "": z = D(1) ^ (D(2) - D(3)): Part2 = Part2 & callOrder & " "
    callOrder = "": z = D(1) + CDbl(T(2) & T(3)): Part2 = Part2 & callOrder & " "
    callOrder = "": z = M3(L(1), L(2), L(3) + D(4)): Part2 = Part2 & callOrder & " "
    callOrder = "": z = M3(L(1), D(2) + D(3), L(4)): Part2 = Part2 & callOrder & " "
    callOrder = "": z = (D(1) > D(2)) + D(3): Part2 = Part2 & callOrder & " "
    callOrder = "": z = D(1) + Not L(2): Part2 = Part2 & callOrder & " "
    callOrder = "": z = L(1) + L(2) + L(3): Part2 = Part2 & callOrder & " "
    callOrder = "": z = L(1) * L(2) + D(3): Part2 = Part2 & callOrder & " "
    callOrder = "": z = T(1) & D(2) + D(3) & T(4): Part2 = Part2 & callOrder & " "
    callOrder = "": z = -(D(1) + D(2)) + D(3): Part2 = Part2 & callOrder & " "
    callOrder = "": z = D(L(1) + L(2)) + D(3): Part2 = Part2 & callOrder & " "
    callOrder = "": z = D(1) + D(L(2) + L(3)): Part2 = Part2 & callOrder & " "
    callOrder = "": z = CStr(D(1) + D(2)) & T(3): Part2 = Part2 & callOrder & " "
    callOrder = "": z = CStr(D(1)) & CStr(D(2) + D(3)): Part2 = Part2 & callOrder & " "
    callOrder = "": z = D(1) + V(2) + D(3): Part2 = Part2 & callOrder & " "
    callOrder = "": z = V(1) + (D(2) + D(3)): Part2 = Part2 & callOrder & " "
    callOrder = "": z = D(1) Mod 5 + D(2): Part2 = Part2 & callOrder & " "
    callOrder = "": z = Gx(D(1) + D(2)): Part2 = Part2 & callOrder & " "
    callOrder = "": z = D(1) + Gx(D(2) + D(3)): Part2 = Part2 & callOrder & " "
    callOrder = "": z = D(1) + D(D(2) + D(3)): Part2 = Part2 & callOrder & " "
    callOrder = "": z = a(D(1) + D(2)): Part2 = Part2 & callOrder & " "
    callOrder = "": z = a(L(1) + L(2)) + a(D(1) + D(2)): Part2 = Part2 & callOrder & " "
End Function

Private Function Part3() As String
    Dim z As Variant
    Dim x As Double
    Dim a(9) As Double
    Dim b1 As Teller
    Dim late As Object
    Set b1 = New Teller
    Set late = b1
    x = 2
    callOrder = "": z = Mx(D(1) + D(2), 5): Part3 = Part3 & callOrder & " "
    callOrder = "": z = Abs(D(1) - D(2)): Part3 = Part3 & callOrder & " "
    callOrder = "": z = IIf(True, D(1) + D(2), D(3) + D(4)): Part3 = Part3 & callOrder & " "
    callOrder = "": z = Round(D(1) + D(2), 1): Part3 = Part3 & callOrder & " "
    callOrder = "": z = L(1) + M3(L(2), 1, L(3)): Part3 = Part3 & callOrder & " "
    callOrder = "": z = V(1) & M3(L(2), 1, L(3)): Part3 = Part3 & callOrder & " "
    callOrder = "": z = L(1) + IIf(B(2), L(3), L(4)): Part3 = Part3 & callOrder & " "
    callOrder = "": z = M3(L(1), L(2), L(3)): Part3 = Part3 & callOrder & " "
    callOrder = "": z = T(1) & Left(T(2), L(3)): Part3 = Part3 & callOrder & " "
    callOrder = "": z = T(1) & Mid(T(2), L(3), L(4)): Part3 = Part3 & callOrder & " "
    callOrder = "": z = L(1) & L(2) & M3(L(3), 1, 2): Part3 = Part3 & callOrder & " "
    callOrder = "": z = M3(M3(L(1), 1, L(2)), 1, L(3)): Part3 = Part3 & callOrder & " "
    callOrder = "": z = b1.D(1) - b1.D(2) * b1.D(3): Part3 = Part3 & callOrder & " "
    callOrder = "": z = b1.L(1) + b1.L(2): Part3 = Part3 & callOrder & " "
    callOrder = "": z = b1.D(1) & (b1.D(2) + b1.D(3)): Part3 = Part3 & callOrder & " "
    callOrder = "": z = late.D(1) + D(2): Part3 = Part3 & callOrder & " "
    callOrder = "": z = Pick(1).D(2) + D(3): Part3 = Part3 & callOrder & " "
    callOrder = "": z = D(1) + Pick(2).D(3): Part3 = Part3 & callOrder & " "
End Function

Private Function Statements() As String
    Dim s As String
    Dim x As Double
    Dim n As Long
    Dim a(9) As Double
    Dim c(9) As Long
    Dim w As Variant
    Dim list As Collection
    w = Array(1, 2, 3)
    Set list = New Collection
    callOrder = "": If D(1) > D(2) Then s = "never"
    s = s & callOrder & " "
    callOrder = "": For n = D(1) + D(2) To D(3) + D(4): Next n: s = s & callOrder & " "
    callOrder = "": Do Until D(1) + D(2) > D(1): Loop: s = s & callOrder & " "
    callOrder = ""
    Select Case D(1) + D(2)
        Case D(3) - D(4), D(5) + D(6)
    End Select
    s = s & callOrder & " "
    callOrder = "": Take D(1) + D(2): s = s & callOrder & " "
    callOrder = "": TakeRef D(1) + D(2): s = s & callOrder & " "
    callOrder = "": Mx D(1), D(2) + D(3): s = s & callOrder & " "
    callOrder = "": Mx D(1) + D(2), D(3): s = s & callOrder & " "
    callOrder = "": list.Add D(1) + D(2): s = s & callOrder & " "
    callOrder = "": a(L(1)) = L(2): s = s & callOrder & " "
    callOrder = "": a(L(1)) = D(2) + D(3): s = s & callOrder & " "
    callOrder = "": a(D(1) + D(2)) = D(3): s = s & callOrder & " "
    callOrder = "": c(L(1)) = L(2): s = s & callOrder & " "
    callOrder = "": c(L(1)) = D(2) + D(3): s = s & callOrder & " "
    callOrder = "": w(L(1)) = L(2): s = s & callOrder & " | "
    x = 1: s = s & (x + Raised(x)) & " "
    x = 1: s = s & (x * 2 + Raised(x)) & " "
    x = 1: s = s & (x * Raised(x) + x) & " "
    x = 1: s = s & CStr(x < Raised(x)) & " "
    n = 1: s = s & (n + RaisedLong(n)) & " "
    n = 1: s = s & (n * 1.5 + RaisedLong(n)) & " "
    Statements = s
End Function

Public Function Probe() As String
    Dim s As String
    s = Part0() & Part1() & Part2() & Part3() & Statements()
    Probe = CStr(VarType(s)) & "|" & s
End Function
