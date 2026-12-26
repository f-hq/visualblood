Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim b As New CBox
    Dim other As New CBox
    Dim rAdd As Long
    Dim rGet As Long
    Dim rRef As Object
    Dim errNo As Long

    other.Value = 99
    CallByName b, "Value", VbLet, 10
    rAdd = CallByName(b, "Add", VbMethod, 5)
    rGet = CallByName(b, "Value", VbGet)
    CallByName b, "Ref", VbSet, other
    Set rRef = CallByName(b, "Ref", VbGet)

    On Error Resume Next
    CallByName b, "NoSuchMember", VbMethod
    errNo = Err.Number
    Err.Clear
    On Error GoTo 0

    Probe = "8|" & CStr(rAdd) & "," & CStr(rGet) & "," & CStr(rRef.Value) & ",E" & CStr(errNo)
End Function
