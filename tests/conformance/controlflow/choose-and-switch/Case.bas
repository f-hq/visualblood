Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r As String
    r = Choose(1, "a", "b", "c") & "," & Choose(3, "a", "b", "c")
    r = r & "," & Choose(1.4, "a", "b") & "," & Choose(1.6, "a", "b")
    r = r & "," & Choose(2.5, "a", "b", "c")
    r = r & ",0=" & IsNull(Choose(0, "a", "b"))
    r = r & ",4=" & IsNull(Choose(4, "a", "b"))

    On Error Resume Next
    Dim v As Variant
    Err.Clear
    v = Choose(Null, "a", "b")
    If Err.Number <> 0 Then
        r = r & ",N=Err" & Err.Number
    Else
        r = r & ",N=" & IsNull(v)
    End If

    r = r & "|" & Switch(False, "a", True, "b", True, "c")
    r = r & "," & Switch(Null, "a", 1 = 1, "ok")
    r = r & ",none=" & IsNull(Switch(False, "a", False, "b"))

    Err.Clear
    v = Switch(True, "a", False)
    r = r & ",odd=" & Err.Number
    On Error GoTo 0

    Probe = VarType(Choose(1, "a")) & "|" & r
End Function
