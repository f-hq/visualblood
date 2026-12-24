Attribute VB_Name = "TextTransforms"
Option Explicit

' Text functions on a log of about 40,000 characters: Mid$ on each character, InStr, Replace,
' UCase$ and Left$. The result depends on every character that the functions return.
Private Function MakeLog(ByVal lines As Long) As String
    Dim i As Long
    Dim level As String
    For i = 1 To lines
        level = "info"
        If i Mod 7 = 0 Then level = "error"
        MakeLog = MakeLog & "job " & CStr(1000 + i) & " level=" & level & " took " & CStr(i * 37 Mod 997) & " ms" & vbLf
    Next i
End Function

Private Function DigitSum(ByVal text As String) As Long
    Dim i As Long
    Dim c As String
    For i = 1 To Len(text)
        c = Mid$(text, i, 1)
        If c >= "0" And c <= "9" Then DigitSum = DigitSum + CLng(c)
    Next i
End Function

Private Function CountOf(ByVal text As String, ByVal part As String) As Long
    Dim pos As Long
    pos = InStr(1, text, part)
    Do While pos > 0
        CountOf = CountOf + 1
        pos = InStr(pos + Len(part), text, part)
    Loop
End Function

Public Function TransformText(ByVal rounds As Long) As Long
    Dim log As String
    Dim changed As String
    Dim i As Long
    log = MakeLog(1200)
    For i = 1 To rounds
        changed = UCase$(Replace(log, "level=error", "level=warning " & CStr(i Mod 10)))
        TransformText = (TransformText * 31 + DigitSum(changed) + CountOf(changed, "WARNING") + Len(Left$(changed, i * 100))) Mod 1000003
    Next i
End Function
