Attribute VB_Name = "VbaProbes"
Option Explicit

' Import this module into a blank Word or Excel project.
' Run PrintProbes and read the Immediate window (Ctrl+G on Windows).
' For automation, call ProbeReport and collect its return string.
' Each row contains a case name, the numeric VBA VarType and a value.
' No document, file, network or process access is required.

Private Sub Increment(ByRef n As Long)
    n = n + 1
End Sub

Private Function OverflowNumber() As Long
    Dim x As Long
    Dim a As Integer
    Dim b As Integer
    a = 2000
    b = 365
    On Error Resume Next
    Err.Clear
    x = a * b
    OverflowNumber = Err.Number
    On Error GoTo 0
End Function

Private Function RowText(ByVal labelText As String, ByVal value As Variant) As String
    Dim s As String
    If IsNull(value) Then
        s = "<Null>"
    ElseIf IsEmpty(value) Then
        s = "<Empty>"
    Else
        s = CStr(value)
    End If
    RowText = labelText & "|" & CStr(VarType(value)) & "|" & s & vbCrLf
End Function

Public Function ProbeReport() As String
    Dim report As String
    Dim v As Variant
    Dim n As Long
    Dim items(-2 To 3) As Integer

    report = RowText("uninitialized", v)
    report = report & RowText("null_add", Null + 1)
    report = report & RowText("true_as_integer", CInt(True))
    report = report & RowText("round_2_5", CInt(2.5))
    report = report & RowText("round_3_5", CInt(3.5))
    report = report & RowText("concat", "1" & "2")
    report = report & RowText("lower_bound", CLng(LBound(items)))
    report = report & RowText("upper_bound", CLng(UBound(items)))

    n = 10
    Call Increment(n)
    report = report & RowText("byref", n)
    n = 10
    Call Increment((n))
    report = report & RowText("parenthesized", n)

    report = report & RowText("integer_product_error", OverflowNumber())
    report = report & RowText("long_product", CLng(2000) * 365)
    ProbeReport = report
End Function

Public Sub PrintProbes()
    Debug.Print ProbeReport()
End Sub
