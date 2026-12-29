Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim vEmpty As Variant, vNull As Variant
    vNull = Null
    Dim b As Byte: b = 1
    Dim i As Integer: i = 2
    Dim l As Long: l = 3
    Dim ll As LongLong: ll = 4^
    Dim sng As Single: sng = 1.5!
    Dim dbl As Double: dbl = 2.5#
    Dim cur As Currency: cur = 3.5@
    Dim dt As Date: dt = #1/2/2024#
    Dim dec As Variant: dec = CDec("1.25")
    Dim er As Variant: er = CVErr(2042)
    Dim arr(1 To 2) As Long
    Probe = "8|" & VarType(vEmpty) & ":" & IsEmpty(vEmpty) & "," & _
            VarType(vNull) & ":" & IsNull(vNull) & "," & _
            VarType(b) & ":" & TypeName(b) & "," & _
            VarType(ll) & ":" & TypeName(ll) & "," & _
            VarType(cur) & ":" & TypeName(cur) & "," & _
            VarType(dt) & ":" & IsDate(dt) & "," & _
            VarType(dec) & ":" & TypeName(dec) & "," & _
            VarType(er) & ":" & IsError(er) & "," & _
            VarType(arr) & ":" & IsArray(arr) & ":" & TypeName(arr)
End Function
