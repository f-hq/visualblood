Attribute VB_Name = "Case"
Option Explicit

Public Function Probe() As String
    Probe = "8|" & CStr(StrComp("abc", "ABC", vbBinaryCompare)) & "," & CStr(StrComp("abc", "ABC", vbTextCompare)) & "," & _
        CStr(StrComp("a", "b", vbBinaryCompare)) & "," & CStr(StrComp("b", "a", vbBinaryCompare)) & "|" & _
        CStr(IsNull(StrComp(Null, "a"))) & "," & CStr(IsNull(StrComp("a", Null))) & "|" & _
        CStr(InStr(1, "Hello World", "world", vbBinaryCompare)) & "," & CStr(InStr(1, "Hello World", "world", vbTextCompare)) & "|" & _
        Replace("aBaB", "b", "X", 1, -1, vbTextCompare)
End Function
