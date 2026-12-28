Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim parts(1 To 16) As String
    parts(1) = Format$(1234.5, "$#,##0.00")
    parts(2) = Format$(-2, "$0.00")
    parts(3) = Format$(5, "0 $")
    parts(4) = Format$(5, "000")
    parts(5) = Format$(7, "00.00")
    parts(6) = Format$(123456789, "000-00-0000")
    parts(7) = Format$(1.5, "0.###")
    parts(8) = Format$(12, "#,##0.##")
    parts(9) = "[" & Format$(0, "#") & "]"
    parts(10) = Format$(1234567, "#,##0,")
    parts(11) = Format$(#3/5/2026#, "d") & "|" & Format$(#3/5/2026#, "m/d")
    parts(12) = Format$(1.005, "0.00")
    parts(13) = Format$(12, "0""-""0") & "," & Format$(12, "0\-0")
    parts(14) = Format$(1E+307, "0.0E+00%")
    parts(15) = Format$(4503599627370497#, "0")
    Dim cjkFmt As String
    cjkFmt = "yyyy" & ChrW(&H5E74) & "mm" & ChrW(&H6708) & "dd" & ChrW(&H65E5)
    Dim cjkOut As String
    cjkOut = Format$(#5/7/2020#, cjkFmt)
    parts(16) = Len(cjkOut) & ":" & Left$(cjkOut, 4) & ":" & AscW(Mid$(cjkOut, 5, 1)) & ":" & Mid$(cjkOut, 6, 2) & ":" & AscW(Mid$(cjkOut, 8, 1)) & ":" & Mid$(cjkOut, 9, 2) & ":" & AscW(Mid$(cjkOut, 11, 1))

    Probe = "8|" & Join(parts, "|")
End Function
