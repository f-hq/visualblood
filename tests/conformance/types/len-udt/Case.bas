Attribute VB_Name = "Case"
Option Explicit

Private Type InnerRec
    a As Byte
    b As Integer
End Type

Private Type FullRec
    b As Byte
    bl As Boolean
    i As Integer
    l As Long
    sng As Single
    d As Double
    cur As Currency
    dt As Date
    ll As LongLong
    fs As String * 10
    vs As String
    v As Variant
    o As Object
    arr(1 To 3) As Long
    sub_rec As InnerRec
End Type

Public Function Probe() As String
    Dim u As FullRec
    Dim ir As InnerRec
    Probe = VarType(Len(u)) & "|" & Len(ir) & "," & Len(u)
End Function
