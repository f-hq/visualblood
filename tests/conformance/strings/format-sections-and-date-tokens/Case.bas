Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim pat As String: pat = "#,##0.00;(#,##0.00);""Zero"""
    Dim n1 As String: n1 = Format$(1234.5, pat)
    Dim n2 As String: n2 = Format$(-42.1, pat)
    Dim n3 As String: n3 = Format$(0, pat)
    Dim dt As Date: dt = DateSerial(2024, 3, 15) + TimeSerial(9, 5, 7)
    Dim d1 As String: d1 = Format$(dt, "yyyy-mm-dd hh:nn:ss")
    Dim d2 As String: d2 = Format$(dt, "ddd mmm q")
    Dim s1 As String: s1 = Format$("ab", "@@@")
    Dim s2 As String: s2 = Format$("ab", "!@@@")
    Dim s3 As String: s3 = Format$("AbC", ">") & "," & Format$("AbC", "<")
    Probe = "8|" & n1 & "|" & n2 & "|" & n3 & "|" & d1 & "|" & d2 & "|[" & s1 & "]|[" & s2 & "]|" & s3
End Function
