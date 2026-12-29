Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim p1 As String: p1 = Partition(0, 0, 9, 5)
    Dim p2 As String: p2 = Partition(5, 0, 9, 5)
    Dim p3 As String: p3 = Partition(-1, 0, 9, 5)
    Dim p4 As String: p4 = Partition(10, 0, 9, 5)
    Dim c1 As Variant: c1 = Choose(1.6, "one", "two", "three")
    Dim c2 As Variant: c2 = Choose(0, "one", "two")
    Dim c3 As Variant: c3 = Choose(5, "one", "two")
    Dim sw As Variant: sw = Switch(False, "a", False, "b")
    Probe = "8|" & p1 & "|" & p2 & "|" & p3 & "|" & p4 & "|" & CStr(c1) & "|" & IsNull(c2) & "," & IsNull(c3) & "," & IsNull(sw)
End Function
