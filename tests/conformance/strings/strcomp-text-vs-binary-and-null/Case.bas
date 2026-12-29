Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r1 As Long: r1 = StrComp("abc", "ABC", vbBinaryCompare)
    Dim r2 As Long: r2 = StrComp("abc", "ABC", vbTextCompare)
    Dim r3 As Long: r3 = StrComp("a", "b", vbBinaryCompare)
    Dim r4 As Long: r4 = StrComp("b", "a", vbBinaryCompare)
    Dim r5 As Variant: r5 = StrComp(Null, "a")
    Dim r6 As Variant: r6 = StrComp("a", Null)
    Probe = "8|" & r1 & "," & r2 & "," & r3 & "," & r4 & "|" & IsNull(r5) & "," & IsNull(r6)
End Function
