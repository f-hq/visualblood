Attribute VB_Name = "TextBench"
Option Explicit

Private mText As String

' Small workloads for the text functions. Each returns a number that does not depend on speed.

Private Function Repeated(ByVal part As String, ByVal size As Long) As String
    Repeated = part
    Do While Len(Repeated) < size
        Repeated = Repeated & Repeated
    Loop
    Repeated = Left$(Repeated, size)
End Function

Public Function MidLoop(ByVal part As String) As Long
    Dim s As String, i As Long, n As Long
    s = Repeated(part, 100000)
    For i = 1 To Len(s)
        If Mid$(s, i, 1) = "a" Then n = n + 1
    Next i
    MidLoop = n
End Function

Private Function CountRef(s As String) As Long
    Dim i As Long
    For i = 1 To Len(s)
        If Mid$(s, i, 1) = "a" Then CountRef = CountRef + 1
    Next i
End Function

Public Function MidByRef(ByVal part As String) As Long
    Dim s As String
    s = Repeated(part, 100000)
    MidByRef = CountRef(s)
End Function

Public Function MidModule(ByVal part As String) As Long
    Dim i As Long
    mText = Repeated(part, 100000)
    For i = 1 To Len(mText)
        If Mid$(mText, i, 1) = "a" Then MidModule = MidModule + 1
    Next i
End Function

Public Function MidBackward(ByVal part As String) As Long
    Dim s As String, i As Long
    s = Repeated(part, 100000)
    For i = Len(s) To 1 Step -1
        If Mid$(s, i, 1) = "a" Then MidBackward = MidBackward + 1
    Next i
End Function

Public Function MidVariant(ByVal part As String) As Long
    Dim v As Variant, i As Long
    v = Repeated(part, 20000)
    For i = 1 To Len(v)
        If Mid(v, i, 1) = "a" Then MidVariant = MidVariant + 1
    Next i
End Function

Public Function LeftRight(ByVal part As String) As Long
    Dim s As String, i As Long
    s = Repeated(part, 1000000)
    For i = 1 To 1000
        LeftRight = LeftRight + Len(Left$(s, 10)) + Len(Right$(s, 10))
    Next i
End Function

Public Function VariantReads(ByVal part As String) As Long
    Dim v As Variant, i As Long
    v = Repeated(part, 10000000)
    For i = 1 To 50
        VariantReads = VariantReads + Len(v) \ 1000000 + InStr(v, "a")
    Next i
End Function

Public Function ReplaceGrow(ByVal part As String) As Long
    Dim s As String
    s = Repeated(part, 10000000)
    ReplaceGrow = Len(Replace(s, "a", "<b>"))
End Function

Public Function ReplaceRare(ByVal part As String) As Long
    Dim s As String
    s = Repeated(part, 10000000)
    ReplaceRare = Len(Replace(s, "a level", "another level"))
End Function

Public Function Cases(ByVal part As String) As Long
    Dim s As String
    s = Repeated(part, 10000000)
    Cases = Len(UCase$(s)) + Len(LCase$(s))
End Function

Public Function BuildOnly(ByVal part As String) As Long
    BuildOnly = Len(Repeated(part, 10000000))
End Function

Public Function StrLoop(ByVal part As String) As Long
    Dim i As Long
    For i = 1 To 200000
        StrLoop = StrLoop + Len(Str$(i)) + Len(Str$(-0.5))
    Next i
End Function

Public Function ShortWords(ByVal part As String) As Long
    Dim i As Long, w As String
    For i = 1 To 200000
        w = Trim$("  Level ")
        If UCase$(Left$(w, 1)) & LCase$(Mid$(w, 2)) = "Level" Then ShortWords = ShortWords + InStr(w, "v")
    Next i
End Function
