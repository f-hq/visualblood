Attribute VB_Name = "Case"
Option Explicit

Private Type TIn
    x As Long
    y As Long
    arr(1 To 3) As Long
End Type

Private Type TOut
    n As Long
    i As TIn
    k(1 To 2) As TIn
End Type

Private Type TDeep
    h(1 To 2) As TOut
End Type

Private g As TDeep

Private Sub Bump(ByRef v As Long)
    v = v + 10
End Sub

Private Sub BumpRec(ByRef r As TIn)
    r.x = r.x + 100
End Sub

Private Sub BumpParam(ParamArray args() As Variant)
    args(0) = args(0) + 5
End Sub

Private Function SideY() As Long
    g.h(1).k(1).y = 77
    SideY = 5
End Function

Private Function SideIdx() As Long
    g.h(1).n = 99
    SideIdx = 2
End Function

Public Function Probe() As String
    Dim o As TOut
    o.n = 1
    o.i.x = 2
    o.i.arr(2) = 3
    o.k(1).x = 4
    Bump o.n
    Bump o.i.arr(2)
    BumpRec o.i
    BumpRec o.k(1)
    BumpParam o.n

    With o.i
        .y = 20
    End With
    With o.k(1)
        .y = 30
    End With

    g.h(1).k(1).x = 0
    g.h(1).k(1).y = 0
    g.h(1).n = 0
    g.h(1).k(1).x = SideY()
    g.h(1).k(SideIdx()).y = 3
    Bump g.h(1).k(1).x

    Probe = "8|" & CStr(o.n) & "," & CStr(o.i.x) & "," & CStr(o.i.y) & "," & CStr(o.i.arr(2)) & "," & _
        CStr(o.k(1).x) & "," & CStr(o.k(1).y) & "|" & _
        CStr(g.h(1).k(1).x) & "," & CStr(g.h(1).k(1).y) & "|" & _
        CStr(g.h(1).n) & "," & CStr(g.h(1).k(2).y)
End Function
