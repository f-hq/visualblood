Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Dim r1 As String, r2 As String, r3 As String
    Dim b As Boolean
    Dim eBad As Long, eUnc As Long, eStart0 As Long
    Dim x As Long

    r1 = CStr(InStr(1, "abc", "")) & "|" & CStr(InStr(2, "abc", "")) & "|" & CStr(InStr(3, "abc", "")) & "|" & CStr(InStr(4, "abc", "")) & "|" & CStr(InStr(1, "", "")) & "|" & CStr(InStr(2, "", ""))
    r2 = CStr(InStrB(1, "abc", "")) & "|" & CStr(InStrB(6, "abc", "")) & "|" & CStr(InStrB(7, "abc", "")) & "|" & CStr(InStrB(1, "", ""))

    On Error Resume Next
    Err.Clear: x = InStr(0, "abc", "a"): eStart0 = Err.Number
    Err.Clear: b = ("a" Like "[z-a]"): eBad = Err.Number
    Err.Clear: b = ("a" Like "["): eUnc = Err.Number
    On Error GoTo 0

    r3 = CStr("?" Like "[?]") & "|" & CStr("*" Like "[*]") & "|" & CStr("#" Like "[#]") & "|" & CStr("" Like "[]") & "|" & CStr("a" Like "[]")
    Probe = "8|" & r1 & "||" & r2 & "||" & CStr(eStart0) & "," & CStr(eBad) & "," & CStr(eUnc) & "||" & r3
End Function
