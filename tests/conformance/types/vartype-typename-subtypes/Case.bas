Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim vEmpty As Variant, vNull As Variant, vErr As Variant
    vNull = Null
    vErr = CVErr(2042)
    Dim i As Integer: i = 1
    Dim l As Long: l = 2
    Dim sg As Single: sg = 3.5!
    Dim db As Double: db = 4.25#
    Dim cu As Currency: cu = CCur(5.5)
    Dim dt As Date: dt = DateSerial(2024, 1, 2)
    Dim st As String: st = "hi"
    Dim bo As Boolean: bo = True
    Dim by As Byte: by = 7
    Dim dc As Variant: dc = CDec("12.34")
    Dim ll As LongLong: ll = 9^
    Dim obj As Object: Set obj = Nothing
    Dim col As New Collection
    Dim la(1) As Long
    Dim sa(1) As String
    Dim va As Variant: va = Array(1, "a")

    Dim p1 As String, p2 As String, p3 As String
    p1 = VarType(vEmpty) & ":" & TypeName(vEmpty) & "," & _
         VarType(vNull) & ":" & TypeName(vNull) & "," & _
         VarType(i) & ":" & TypeName(i) & "," & _
         VarType(l) & ":" & TypeName(l) & "," & _
         VarType(sg) & ":" & TypeName(sg) & "," & _
         VarType(db) & ":" & TypeName(db)
    p2 = VarType(cu) & ":" & TypeName(cu) & "," & _
         VarType(dt) & ":" & TypeName(dt) & "," & _
         VarType(st) & ":" & TypeName(st) & "," & _
         VarType(obj) & ":" & TypeName(obj) & "," & _
         VarType(col) & ":" & TypeName(col) & "," & _
         VarType(vErr) & ":" & TypeName(vErr)
    p3 = VarType(bo) & ":" & TypeName(bo) & "," & _
         VarType(dc) & ":" & TypeName(dc) & "," & _
         VarType(by) & ":" & TypeName(by) & "," & _
         VarType(ll) & ":" & TypeName(ll) & "," & _
         VarType(la) & ":" & TypeName(la) & "," & _
         VarType(sa) & ":" & TypeName(sa) & "," & _
         VarType(va) & ":" & TypeName(va)
    Probe = "8|" & p1 & "|" & p2 & "|" & p3
End Function
