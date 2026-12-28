Attribute VB_Name = "Case"
Option Explicit
Private hits As String

Private Function Mark(ByVal tag As String, ByVal v As Variant) As Variant
    hits = hits & tag
    Mark = v
End Function

Public Function Probe() As String
    hits = ""
    Dim r1 As Variant: r1 = IIf(True, Mark("A", 10), Mark("B", 20))
    Dim c0 As Variant: c0 = Choose(0, "a", "b")
    Dim c2 As Variant: c2 = Choose(2.4, "a", "b", "c")
    Dim c9 As Variant: c9 = Choose(9, "a", "b")
    Dim sw1 As Variant: sw1 = Switch(False, "no", True, "yes", True, "later")
    Dim sw0 As Variant: sw0 = Switch(False, "no")
    Probe = "8|" & CStr(r1) & ":" & hits & "|" & CStr(IsNull(c0)) & "," & CStr(c2) & "," & CStr(IsNull(c9)) & "|" & CStr(sw1) & "," & CStr(IsNull(sw0))
End Function
