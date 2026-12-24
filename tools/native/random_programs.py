"""Random VBA programs for comparing `vb build` with `vb run`.

The same seed always gives the same program. Each one compiles, ends by itself, and prints what
its variables hold. They mix numbers that overflow, ByRef parameters, arrays, texts, Variants,
loops that end early, `GoTo` in both directions, `On Error` in all its forms, and objects that
end. An error is as good a result as an output, because both programs must do the same.
"""

from __future__ import annotations

import random

CELL = """VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cell"
Option Explicit
Private held As Long
Public Tag As String
Public Peer As Cell
Public Extra As Variant
Public Property Get Amount() As Long
    Amount = held
End Property
Public Property Let Amount(ByVal value As Long)
    held = value Mod 9973
End Property
Public Function Grow(ByRef by As Long, Optional ByVal times As Long = 2) As Long
    held = held + by * times
    by = by + 1
    Grow = held
End Function
Public Sub Fail(ByVal number As Long)
    If number > 0 Then Err.Raise 1000 + number, "Cell", "asked to fail"
End Sub
Private Sub Class_Terminate()
    Ended = Ended + 1
    If Tag = "loud" Then Debug.Print "end " & held
End Sub
"""

HEAD = """Attribute VB_Name = "Main"
Option Explicit
Public Ended As Long
Private gn As Long, gs As String, gd As Double
Private ga(-2 To 6) As Long, gt(3) As String, gf(1, 2) As Double

Private Function Mix(ByVal x As Long, ByVal y As Long) As Long
    Dim k As Long
    For k = 1 To 5
        x = (x * 31 + y) Mod 10007
        If x < 0 Then x = -x
        If x Mod 13 = 5 Then Exit For
    Next k
    Mix = x + k
End Function
Private Function Fib(ByVal n As Long) As Long
    If n < 2 Then Fib = n Else Fib = Fib(n - 1) + Fib(n - 2)
End Function
Private Sub Bump(ByRef x As Long, ByVal by As Long)
    x = x + by
    gn = gn + 1
End Sub
Private Sub Swap(ByRef x As Long, ByRef y As Long)
    Dim t As Long
    t = x: x = y: y = t
End Sub
Private Function Join2(ByVal x As String, ByRef y As String) As String
    Join2 = Left$(x & "|" & y, 40)
    y = Mid$(y, 2)
End Function
Private Function Any2(ByVal v As Variant, ByVal k As Long) As Variant
    If k Mod 3 = 0 Then Any2 = v Else If k Mod 3 = 1 Then Any2 = v & k Else Any2 = k
End Function
"""

LONGS = ["a", "b", "n", "m", "gn"]
TEXTS = ["s", "t", "gs"]
DOUBLES = ["d", "gd"]


class Maker:
    def __init__(self, seed: int) -> None:
        self.r = random.Random(seed)
        self.lines: list[str] = []
        self.labels = 0
        self.loops: list[str] = []
        self.is_in_each = False

    def pick(self, *choices: str) -> str:
        return self.r.choice(choices)

    # Expressions ------------------------------------------------------------

    def place(self) -> str:
        return self.pick(*LONGS, "ga(%s)" % self.pick("-2", "0", "6", "n Mod 7", "a"), "dyn(%s)" % self.pick("1", "2", "3", "b"))

    def number(self, depth: int = 0) -> str:
        if depth > 2 or self.r.random() < 0.45:
            return self.pick(self.place(), self.pick(*LONGS), str(self.r.choice([0, 1, 2, 3, 7, -1, 100, 32767, 65521, 2147483647])))
        x, y = self.number(depth + 1), self.number(depth + 1)
        return self.pick(
            f"({x} + {y})", f"({x} - {y})", f"({x} * {y})", f"({x} \\ {y})", f"({x} Mod {y})", f"({x} And {y})", f"({x} Xor {y})",
            f"-({x})", f"Mix({x}, {y})", "Fib(n And 7)", f"Len({self.text(2)})", f"InStr(1, {self.text(2)}, {self.text(2)})", f"CLng({self.real(2)})", "UBound(dyn)",
        )

    def real(self, depth: int = 0) -> str:
        if depth > 1 or self.r.random() < 0.5:
            return self.pick(*DOUBLES, "1.5", "0.1", "-3#", "1E+300", f"gf(1, {self.pick('0', '2', 'n And 3')})")
        return self.pick(f"({self.real(2)} * {self.real(2)})", f"({self.real(2)} / {self.real(2)})", f"({self.number(2)} / {self.number(2)})", f"Sqr(Abs({self.real(2)}))", f"({self.real(2)} + {self.number(2)})")

    def text(self, depth: int = 0) -> str:
        if depth > 1 or self.r.random() < 0.5:
            return self.pick(*TEXTS, '"ab"', '""', '"x1"', '"naïve"', "gt(%s)" % self.pick("0", "3", "n And 3"))
        return self.pick(
            f"({self.text(2)} & {self.text(2)})", f"Mid$({self.text(2)}, {self.pick('1', '2', 'n')}, {self.pick('1', '3', 'm')})", f"UCase$({self.text(2)})",
            f"CStr({self.number(2)})", f"Join2({self.text(2)}, {self.pick(*TEXTS)})", f"Replace({self.text(2)}, \"a\", \"bb\")", f"Left$({self.text(2)}, {self.pick('1', 'n')})",
        )

    def anything(self) -> str:
        return self.pick("v", "w", self.number(1), self.text(1), self.real(1), "Null", "Empty", f"Any2({self.pick('v', 'w', 's')}, n)")

    def test(self) -> str:
        sign = self.pick("<", "<=", "=", "<>", ">", ">=")
        plain = self.pick(f"{self.number(1)} {sign} {self.number(1)}", f"{self.text(1)} {sign} {self.text(1)}", f"{self.real(1)} {sign} {self.real(1)}", "flag", "one Is Nothing")
        return self.pick(plain, plain, f"Not ({plain})", f"({plain}) And flag", f"({plain}) Or n > 3")

    # Statements -------------------------------------------------------------

    def simple(self) -> str:
        kinds = [
            lambda: f"{self.place()} = {self.number()}", lambda: f"{self.place()} = {self.number()}", lambda: f"small = {self.number(1)}",
            lambda: f"{self.pick(*DOUBLES)} = {self.real()}", lambda: f"gf(1, {self.pick('0', '1', '3')}) = {self.real(1)}",
            lambda: f"{self.pick(*TEXTS)} = Left$({self.text()}, 60)", lambda: f"gt({self.pick('0', '1', '4')}) = {self.text(1)}",
            lambda: f"flag = {self.test()}", lambda: f"{self.pick('v', 'w')} = {self.anything()}", lambda: f"v = {self.pick('v', 'w')} {self.pick('+', '&', '*', '-', '<')} {self.anything()}",
            lambda: f"Bump {self.place()}, {self.number(1)}", lambda: f"Swap {self.place()}, {self.place()}",
            lambda: f"ReDim Preserve dyn(1 To {self.pick('2', '5', 'm And 7')})", lambda: "Err.Clear", lambda: f"n = n + Err.Number", lambda: f"If n = {self.r.randrange(9)} Then Err.Raise {self.pick('5', '1234')}",
            lambda: f"Debug.Print {self.pick('n', 's', 'd', 'flag', 'small', 'Err.Number')}",
            lambda: "Set one = New Cell", lambda: f"Set {self.pick('one', 'two')} = {self.pick('one', 'two', 'Nothing')}", lambda: "Set loose = one", lambda: f"one.Amount = {self.number(1)}",
            lambda: f"n = one.Grow({self.pick('a', 'b', 'n')})", lambda: f"loose.Amount = {self.pick('n', 's', 'v')}", lambda: f"v = loose.Grow({self.pick('a', 'v')}, 3)",
            lambda: f"one.Tag = {self.pick(chr(34) + 'loud' + chr(34), 's')}", lambda: "Set one.Peer = two", lambda: f"one.Extra = {self.anything()}", lambda: f"one.Fail {self.pick('0', '1', 'n')}",
            lambda: "all.Add one", lambda: f"all.Add {self.pick('n', 's')}", lambda: f"If all.Count > 0 Then all.Remove {self.pick('1', 'all.Count', '9')}", lambda: "n = n + all.Count",
        ]
        return self.r.choice(kinds)()

    def block(self, count: int, depth: int) -> None:
        for _ in range(count):
            self.statement(depth)

    def put(self, text: str) -> None:
        self.lines.append("    " + text)

    def statement(self, depth: int) -> None:
        roll = self.r.random()
        size = self.r.randint(1, 3)
        if depth >= 4 or roll < 0.55:
            self.put(self.simple())
        elif roll < 0.70:
            self.put(f"If {self.test()} Then")
            self.block(size, depth + 1)
            if self.r.random() < 0.4:
                self.put(f"ElseIf {self.test()} Then")
                self.block(size, depth + 1)
            if self.r.random() < 0.5:
                self.put("Else")
                self.block(size, depth + 1)
            self.put("End If")
        elif roll < 0.80:
            counter = f"i{depth}"
            step = self.pick("1 To 4", "3 To 1 Step -1", f"1 To {self.pick('n And 7', 'Len(s)')}", "-1 To 5 Step 3")
            self.loops.append("For")
            self.put(f"For {counter} = {step}")
            self.block(size, depth + 1)
            self.put(f"Next {counter}")
            self.loops.pop()
        elif roll < 0.86:
            head, tail = self.r.choice([(f"Do While {self.test()}", "Loop"), ("Do", f"Loop Until {self.test()}"), (f"Do Until {self.test()}", "Loop"), ("Do", "Loop")])
            self.loops.append("Do")
            self.put(head)
            self.put("fuel = fuel - 1: If fuel < 0 Then Exit Do")
            self.block(size, depth + 1)
            self.put(tail)
            self.loops.pop()
        elif roll < 0.91:
            self.put(f"Select Case {self.pick('n And 7', 's', 'm')}")
            self.put(f"Case {self.pick('1, 3', '0 To 2', 'Is > 5')}")
            self.block(size, depth + 1)
            self.put("Case 4")
            self.block(1, depth + 1)
            self.put("Case Else")
            self.block(1, depth + 1)
            self.put("End Select")
        elif roll < 0.94 and not self.is_in_each:
            self.is_in_each = True
            self.loops.append("For")
            self.put(f"For Each item In {self.pick('all', 'dyn')}")
            self.block(1, depth + 1)
            self.put("Next item")
            self.loops.pop()
            self.is_in_each = False
        elif self.loops and roll < 0.98:
            self.put(f"If {self.test()} Then Exit {self.pick(*self.loops)}")
        elif self.labels:
            self.put(f"If {self.test()} And fuel > 0 Then fuel = fuel - 1: GoTo L{self.r.randrange(self.labels)}")
        else:
            self.put(f"If {self.test()} Then Exit Function")

    def procedure(self, name: str) -> str:
        self.lines, self.loops = [], []
        form = self.r.choice(["none", "none", "next", "label", "label"])
        parts = self.r.randint(1, 4)
        self.labels = self.r.choice([0, 0, parts])
        if form == "next":
            self.put("On Error Resume Next")
        elif form == "label":
            self.put("On Error GoTo Oops")
        for part in range(parts):
            if self.labels:
                self.lines.append(f"L{part}:")
            self.block(self.r.randint(1, 4), 0)
            if self.r.random() < 0.15:
                self.put(self.pick("On Error GoTo 0", "On Error Resume Next"))
        self.put(f"{name} = n + m")
        self.put("Exit Function")
        if form == "label":
            self.lines.append("Oops:")
            self.put("m = m + Err.Number: fuel = fuel - 1")
            self.put(f"If fuel < 0 Then {self.pick('Exit Function', 'On Error GoTo 0: Err.Raise 77')}")
            if self.r.random() < 0.3:
                self.put(self.simple())
            self.put(self.pick("Resume Next", "Resume Next", "Resume After", "n = 1: a = 1: b = 1: Resume", "Err.Clear"))
            self.lines.append("After:")
            self.put(f"{name} = m")
        return "\n".join([
            f"Private Function {name}(ByVal n As Long, ByRef a As Long, ByVal s As String, ByVal v As Variant) As Long",
            "    Dim b As Long, m As Long, fuel As Long, i0 As Long, i1 As Long, i2 As Long, i3 As Long, small As Integer",
            "    Dim d As Double, t As String, flag As Boolean, w As Variant, item As Variant, dyn() As Long",
            "    Dim one As Cell, two As Cell, loose As Object, all As New Collection",
            "    fuel = 12: b = 2: t = \"t\": ReDim dyn(1 To 3): Set one = New Cell: Set loose = one",
            *self.lines, "End Function", "",
        ])


def program(seed: int) -> dict[str, str]:
    """The files of a program."""
    maker = Maker(seed)
    names = ["Work1", "Work2", "Work3"]
    text = [HEAD, *(maker.procedure(name) for name in names), "Public Sub Main()", "    Dim x As Long, k As Long"]
    text.append(maker.pick("    On Error Resume Next", "    On Error Resume Next", "    x = 1"))
    for name in names:
        text.append(f"    For k = 1 To {maker.pick('1', '3')}")
        text.append(f"        Debug.Print {name}(k * {maker.pick('1', '7', '50000')}, x, {maker.pick(chr(34) * 2, chr(34) + 'abcab' + chr(34))}, {maker.pick('k', 'Null', chr(34) + '12' + chr(34), '2.5')})")
        text.append("    Next k")
    text += ["    Debug.Print x; gn; gd".replace(";", " & \",\" &"), "    Debug.Print gs & \"|\" & gt(0) & \"|\" & Ended & \"|\" & ga(0)", "End Sub", ""]
    return {"Main.bas": "\n".join(text), "Cell.cls": CELL}
