Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim o As New DefVal520
    o.Val = 42
    Dim vLet As Variant, vSet As Variant
    Dim eLet As Long, eCmp As Long, eAdd As Long
    Dim cRes As Variant, aRes As Long
    On Error Resume Next
    Err.Clear
    vLet = o
    eLet = Err.Number
    Set vSet = o
    Err.Clear
    cRes = (vSet = 42)
    eCmp = Err.Number
    Err.Clear
    aRes = CLng(vSet) + 8
    eAdd = Err.Number
    On Error GoTo 0
    Probe = "8|let=" & eLet & ":" & IsObject(vLet) & ":" & VarType(vLet) & ":" & vLet & "|set=" & IsObject(vSet) & ":" & TypeName(vSet) & "|cmp=" & eCmp & ":" & cRes & "|add=" & eAdd & ":" & aRes
End Function
