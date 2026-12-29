Attribute VB_Name = "FileIoScenarios"
Option Explicit

' Clean-room VBA File I/O ground-truth suite captured against 64-bit Microsoft Excel 7.1
' and replayed in-memory on Visual Blood's MemoryFileSystem (caps: []).
' Every scenario operates strictly inside the caller-supplied `root` folder.

Private Type PackedRec
    b As Byte
    i As Integer
    l As Long
    fl As Boolean
    c As Currency
    dt As Date
    fs As String * 4
    vs As String
End Type

Private Type SmallRec
    id As Long
    tag As String * 8
End Type

Private Type TooBigRec
    a As Long
    b As Long
    c As Long
    d As Long
    e As Long
End Type

Private Type ArrUdt
    x(1 To 2) As String * 2
    y As Integer
End Type

Private Type ShortCheckRec
    x As Long
    y As Integer
End Type

Private Type AuditChild
    v As Long
End Type

Private Type AuditParent
    a(1 To 2) As AuditChild
End Type

Private Type AuditHeader
    b(0 To 3) As Byte
    n(1 To 2) As Long
End Type

Private Type AuditShortVarRec
    v As Variant
End Type

Private Type DynChildRec
    x As Long
    s As String * 2
End Type

Private Type DynParentRec
    items() As DynChildRec
End Type

Private Type DynMixedRec
    words() As String
    vals() As Variant
End Type

Private Type MatrixRec
    g(1 To 2, 1 To 3) As Integer
    d() As Long
End Type

Private gFixedVarArr(1 To 2) As Variant

Private Type InnerRec
    code As Integer
    label As String * 4
End Type

Private Type OuterRec
    hdr As InnerRec
    note As String
    tail As Byte
End Type

Private Type VarFieldRec
    v As Variant
    n As Long
End Type

Private Type TickItem
    n As Long
End Type

Private Type TickHolder
    items(1 To 3) As TickItem
End Type

Private modVar As Variant
Private tickCount As Long

Private Function MakeVarValue() As Variant
    MakeVarValue = CInt(7)
End Function

Private Function BumpTick() As Long
    tickCount = tickCount + 1
    BumpTick = 2
End Function

Private Function ReadAllHex(ByVal path As String) As String
    Dim f As Integer
    f = FreeFile
    Open path For Binary Access Read As #f
    Dim n As Long
    n = LOF(f)
    Dim out As String
    out = ""
    If n > 0 Then
        Dim buf() As Byte
        ReDim buf(0 To n - 1)
        Get #f, 1, buf
        Dim idx As Long
        For idx = 0 To n - 1
            Dim h As String
            h = Hex$(buf(idx))
            If Len(h) = 1 Then h = "0" & h
            out = out & h
        Next idx
    End If
    Close #f
    ReadAllHex = out
End Function

Private Function ReadAllBytesHexLoop(ByVal path As String) As String
    Dim f As Integer
    f = FreeFile
    Open path For Binary Access Read As #f
    Dim n As Long
    n = LOF(f)
    Dim out As String
    out = ""
    Dim idx As Long
    Dim b As Byte
    For idx = 1 To n
        Get #f, idx, b
        Dim h As String
        h = Hex$(b)
        If Len(h) = 1 Then h = "0" & h
        out = out & h
    Next idx
    Close #f
    ReadAllBytesHexLoop = out
End Function

Private Sub WriteRawBytes(ByVal path As String, ByVal text As String)
    Dim f As Integer
    f = FreeFile
    Open path For Binary As #f
    Dim i As Long
    Dim b As Byte
    For i = 1 To Len(text)
        b = Asc(Mid$(text, i, 1))
        Put #f, i, b
    Next i
    Close #f
End Sub

Public Function PrintSpacingAndZones(ByVal root As String) As String
    Dim p As String
    p = root & "\print.txt"
    Dim f As Integer
    f = FreeFile
    Open p For Output As #f
    Print #f, "A"; 42; -7; True; "B"
    Print #f, "X", "Y"
    Print #f, "P"; Spc(3); "Q"; Tab(10); "R";
    Close #f
    PrintSpacingAndZones = ReadAllBytesHexLoop(p)
End Function

Public Function WriteFormatting(ByVal root As String) As String
    Dim p As String
    p = root & "\write.txt"
    Dim f As Integer
    f = FreeFile
    Open p For Output As #f
    Write #f, "hi", 42, -7, 3.5, True, False, Null, Empty, #1/2/2024#
    Close #f
    WriteFormatting = ReadAllBytesHexLoop(p)
End Function

Public Function InputRoundTrip(ByVal root As String) As String
    Dim p As String
    p = root & "\rt.txt"
    Dim f As Integer
    f = FreeFile
    Open p For Output As #f
    Write #f, "hello", 123, -45.5, True, False, Null, #1/2/2024#
    Close #f

    Dim s As String, n As Long, d As Double, b1 As Boolean, b2 As Boolean
    Dim vn As Variant, dt As Date
    f = FreeFile
    Open p For Input As #f
    Input #f, s, n, d, b1, b2, vn, dt
    Dim atEof As Boolean
    atEof = EOF(f)
    Close #f
    InputRoundTrip = s & "|" & CStr(n) & "|" & CStr(d) & "|" & CStr(b1) & "|" & CStr(b2) & "|" & CStr(IsNull(vn)) & "|" & CStr(CLng(dt)) & "|" & CStr(atEof)
End Function

Public Function InputUnquotedAndEof(ByVal root As String) As String
    Dim p As String
    p = root & "\unq.txt"
    WriteRawBytes p, "123, -45.5, ""hi,there"", #TRUE#, #FALSE#, #NULL#, #2024-01-02#" & vbCrLf
    Dim v1 As Variant, v2 As Variant, v3 As Variant, v4 As Variant, v5 As Variant, v6 As Variant, v7 As Variant
    Dim f As Integer
    f = FreeFile
    Open p For Input As #f
    Dim e0 As Boolean
    e0 = EOF(f)
    Input #f, v1, v2, v3, v4, v5, v6, v7
    Dim e1 As Boolean
    e1 = EOF(f)
    Close #f
    InputUnquotedAndEof = CStr(e0) & "|" & CStr(VarType(v1)) & ":" & CStr(v1) & "|" & CStr(VarType(v2)) & ":" & CStr(v2) & "|" & CStr(v3) & "|" & CStr(v4) & "|" & CStr(v5) & "|" & CStr(IsNull(v6)) & "|" & CStr(VarType(v7)) & ":" & CStr(CLng(v7)) & "|" & CStr(e1)
End Function

Public Function LineInputEndings(ByVal root As String) As String
    Dim p As String
    p = root & "\lines.txt"
    WriteRawBytes p, "one" & vbCrLf & "two" & vbLf & "" & vbCrLf & "last"
    Dim f As Integer
    f = FreeFile
    Open p For Input As #f
    Dim ln As String, res As String, cnt As Long
    res = ""
    cnt = 0
    Do While Not EOF(f)
        Line Input #f, ln
        cnt = cnt + 1
        ln = Replace$(Replace$(ln, vbCr, "<CR>"), vbLf, "<LF>")
        res = res & "[" & ln & "]"
    Loop
    Close #f
    LineInputEndings = CStr(cnt) & "|" & res
End Function

Public Function InputCharsAndPositions(ByVal root As String) As String
    Dim p As String
    p = root & "\chars.txt"
    WriteRawBytes p, "ABCDEFGHIJ"
    Dim f As Integer
    f = FreeFile
    Open p For Input As #f
    Dim s1 As String, s2 As String
    Dim lofv As Long, sk1 As Long, e1 As Boolean, e2 As Boolean
    lofv = LOF(f)
    s1 = Input$(4, #f)
    sk1 = Seek(f)
    e1 = EOF(f)
    s2 = Input(6, #f)
    e2 = EOF(f)
    Close #f
    InputCharsAndPositions = CStr(lofv) & "|" & s1 & "|" & CStr(sk1) & "|" & CStr(e1) & "|" & s2 & "|" & CStr(e2)
End Function

Public Function AppendMode(ByVal root As String) As String
    Dim p As String
    p = root & "\app.txt"
    Dim f As Integer
    f = FreeFile
    Open p For Output As #f
    Print #f, "first"
    Close #f
    f = FreeFile
    Open p For Append As #f
    Print #f, "second"
    Close #f
    AppendMode = ReadAllBytesHexLoop(p)
End Function

Public Function BinaryPutGetScalars(ByVal root As String) As String
    Dim p As String
    p = root & "\bin.dat"
    Dim f As Integer
    f = FreeFile
    Open p For Binary As #f
    Dim b As Byte, i As Integer, l As Long, d As Double, c As Currency, dt As Date, fl As Boolean
    b = 17: i = 2233: l = 44556677: d = 3.25: c = CCur(1.2345): dt = #1/2/2024#: fl = True
    Put #f, 1, b
    Put #f, , i
    Put #f, , l
    Put #f, , d
    Put #f, , c
    Put #f, , dt
    Put #f, , fl
    Dim lofv As Long, skv As Long, locv As Long
    lofv = LOF(f)
    skv = Seek(f)
    locv = Loc(f)
    Close #f

    Dim b2 As Byte, i2 As Integer, l2 As Long, d2 As Double, c2 As Currency, dt2 As Date, fl2 As Boolean
    f = FreeFile
    Open p For Binary As #f
    Get #f, 1, b2
    Get #f, , i2
    Get #f, , l2
    Get #f, , d2
    Get #f, , c2
    Get #f, , dt2
    Get #f, , fl2
    Close #f
    BinaryPutGetScalars = CStr(lofv) & "|" & CStr(skv) & "|" & CStr(locv) & "|" & CStr(b2) & "," & CStr(i2) & "," & CStr(l2) & "," & CStr(d2) & "," & CStr(c2) & "," & CStr(CLng(dt2)) & "," & CStr(fl2) & "|" & ReadAllBytesHexLoop(p)
End Function

Public Function BinaryPutGetPackedUdt(ByVal root As String) As String
    Dim p As String
    p = root & "\udt.dat"
    Dim r As PackedRec, r2 As PackedRec
    r.b = 17
    r.i = 2233
    r.l = 44556677
    r.fl = True
    r.c = CCur(1.2345)
    r.dt = #1/2/2024#
    r.fs = "ABCD"
    r.vs = "xyz"

    Dim f As Integer
    f = FreeFile
    Open p For Binary As #f
    Put #f, 1, r
    Dim lofv As Long
    lofv = LOF(f)
    Close #f

    f = FreeFile
    Open p For Binary As #f
    Get #f, 1, r2
    Close #f
    BinaryPutGetPackedUdt = CStr(lofv) & "|" & CStr(r2.b) & "," & CStr(r2.i) & "," & CStr(r2.l) & "," & CStr(r2.fl) & "," & CStr(r2.c) & "," & CStr(CLng(r2.dt)) & "," & r2.fs & "," & r2.vs & "|" & ReadAllBytesHexLoop(p)
End Function

Public Function RandomRecordsAndErrors(ByVal root As String) As String
    Dim p As String
    p = root & "\rand.dat"
    Dim r1 As SmallRec, r3 As SmallRec, g1 As SmallRec, g3 As SmallRec
    r1.id = 101: r1.tag = "FIRST   "
    r3.id = 303: r3.tag = "THIRD   "

    Dim f As Integer
    f = FreeFile
    Open p For Random As #f Len = 16
    Put #f, 1, r1
    Put #f, 3, r3
    Dim lofv As Long, locv As Long, skv As Long
    lofv = LOF(f)
    locv = Loc(f)
    skv = Seek(f)
    Get #f, 3, g3
    Get #f, 1, g1

    On Error Resume Next
    Dim big As TooBigRec
    Put #f, 4, big
    Dim errBig As Long
    errBig = Err.Number
    Err.Clear
    On Error GoTo 0
    Close #f
    RandomRecordsAndErrors = CStr(lofv) & "|" & CStr(locv) & "|" & CStr(skv) & "|" & CStr(g1.id) & ":" & Trim$(g1.tag) & "|" & CStr(g3.id) & ":" & Trim$(g3.tag) & "|err=" & CStr(errBig)
End Function

Public Function FreeFileAndMultiClose(ByVal root As String) As String
    Dim p1 As String, p2 As String
    p1 = root & "\ff1.txt"
    p2 = root & "\ff2.txt"
    Dim f1 As Integer, f2 As Integer, f3 As Integer, f4 As Integer
    f1 = FreeFile(0)
    Open p1 For Output As #f1
    Dim attr1 As Long
    attr1 = FileAttr(f1, 1)
    f2 = FreeFile(0)
    f3 = FreeFile(1)
    Open p2 For Binary As #f3
    Dim attr3 As Long
    attr3 = FileAttr(f3, 1)
    Close #f1, #f3
    f4 = FreeFile(0)
    Open p1 For Input As #f4
    Reset
    Dim f5 As Integer
    f5 = FreeFile(0)
    FreeFileAndMultiClose = CStr(f1) & "," & CStr(f2) & "," & CStr(f3) & "," & CStr(f4) & "," & CStr(f5) & "|attr=" & CStr(attr1) & "," & CStr(attr3)
End Function

Public Function AccessReadAndFileCopyGuards(ByVal root As String) As String
    Dim p1 As String, p2 As String
    p1 = root & "\src.txt"
    p2 = root & "\dst.txt"
    WriteRawBytes p1, "HELLO"

    Dim f As Integer
    f = FreeFile
    Open p1 For Binary Access Read As #f
    On Error Resume Next
    Dim b As Byte
    b = 65
    Put #f, 1, b
    Dim errRo As Long
    errRo = Err.Number
    Err.Clear
    FileCopy p1, p2
    Dim errOpenCopy As Long
    errOpenCopy = Err.Number
    Err.Clear
    On Error GoTo 0
    Close #f

    FileCopy p1, p2
    Dim dstHex As String
    dstHex = ReadAllBytesHexLoop(p2)

    On Error Resume Next
    FileCopy p1, p1
    Dim errSame As Long
    errSame = Err.Number
    Err.Clear
    On Error GoTo 0
    AccessReadAndFileCopyGuards = "ro=" & CStr(errRo) & "|openCopy=" & CStr(errOpenCopy) & "|same=" & CStr(errSame) & "|dst=" & dstHex & "|src=" & ReadAllBytesHexLoop(p1)
End Function

Public Function DirsCurDirChDir(ByVal root As String) As String
    Dim sub1 As String
    sub1 = root & "\worksub"
    MkDir sub1
    Dim prev As String
    prev = CurDir$
    ChDir sub1
    WriteRawBytes "rel.txt", "12345"
    Dim flen As Long
    flen = FileLen("rel.txt")
    Kill "rel.txt"
    ChDir root
    RmDir sub1
    ChDir prev
    DirsCurDirChDir = "len=" & CStr(flen) & "|after=" & Dir$(sub1, vbDirectory)
End Function

Public Function DirWildcardsAndAttrs(ByVal root As String) As String
    WriteRawBytes root & "\alpha.txt", "a"
    WriteRawBytes root & "\beta.log", "b"
    WriteRawBytes root & "\apex.txt", "c"
    MkDir root & "\subd"

    Dim names(1 To 4) As String
    Dim n As Long
    n = 0
    Dim hit As String
    hit = Dir$(root & "\a*.txt")
    Do While hit <> ""
        n = n + 1
        names(n) = LCase$(hit)
        hit = Dir$()
    Loop
    If n = 2 And names(1) > names(2) Then
        Dim tmp As String
        tmp = names(1): names(1) = names(2): names(2) = tmp
    End If
    Dim logHit As String
    logHit = LCase$(Dir$(root & "\*.log"))
    Dim dirHit As String
    dirHit = LCase$(Dir$(root & "\subd", vbDirectory))
    Dim dirAttr As Long
    dirAttr = GetAttr(root & "\subd") And vbDirectory

    SetAttr root & "\alpha.txt", vbReadOnly
    Dim roAttr As Long
    roAttr = GetAttr(root & "\alpha.txt") And vbReadOnly
    SetAttr root & "\alpha.txt", vbNormal
    Dim normAttr As Long
    normAttr = GetAttr(root & "\alpha.txt") And vbReadOnly

    DirWildcardsAndAttrs = CStr(n) & ":" & names(1) & "," & names(2) & "|" & logHit & "|" & dirHit & "|d=" & CStr(dirAttr) & "|ro=" & CStr(roAttr) & "," & CStr(normAttr)
End Function

Public Function NameRenameAndKill(ByVal root As String) As String
    Dim p1 As String, p2 As String
    p1 = root & "\old.txt"
    p2 = root & "\new.txt"
    WriteRawBytes p1, "OK"
    Name p1 As p2
    Dim dOld As String, dNew As String, dAfter As String
    dOld = Dir$(p1)
    dNew = LCase$(Dir$(p2))
    Kill p2
    dAfter = Dir$(p2)
    On Error Resume Next
    Kill p2
    Dim errMiss As Long
    errMiss = Err.Number
    Err.Clear
    On Error GoTo 0
    NameRenameAndKill = "[" & dOld & "]|" & dNew & "|[" & dAfter & "]|miss=" & CStr(errMiss)
End Function

Public Function ErrorCodesMatrix(ByVal root As String) As String
    Dim eOpenMiss As Long, eCloseUnopen As Long, eBadFile As Long, eAlreadyOpen As Long, eMkDup As Long, eRmNonEmpty As Long
    On Error Resume Next
    Open root & "\nope.txt" For Input As #1
    eOpenMiss = Err.Number: Err.Clear

    Close #99
    eCloseUnopen = Err.Number: Err.Clear

    Dim s As String
    Line Input #99, s
    eBadFile = Err.Number: Err.Clear

    Open root & "\dup.txt" For Output As #1
    Open root & "\dup2.txt" For Output As #1
    eAlreadyOpen = Err.Number: Err.Clear
    Close #1

    MkDir root & "\d1"
    MkDir root & "\d1"
    eMkDup = Err.Number: Err.Clear

    WriteRawBytes root & "\d1\inside.txt", "x"
    RmDir root & "\d1"
    eRmNonEmpty = Err.Number: Err.Clear
    On Error GoTo 0

    ErrorCodesMatrix = "miss=" & CStr(eOpenMiss) & "|close99=" & CStr(eCloseUnopen) & "|bad=" & CStr(eBadFile) & "|dup=" & CStr(eAlreadyOpen) & "|mkdup=" & CStr(eMkDup) & "|rmne=" & CStr(eRmNonEmpty)
End Function

Public Function WriteInputCvErr(ByVal root As String) As String
    Dim p As String
    p = root & "\cverr.csv"
    Dim f As Integer
    f = FreeFile
    Open p For Output As #f
    Write #f, CVErr(5), CVErr(2042), True, Null
    Close #f

    Dim raw As String
    f = FreeFile
    Open p For Input As #f
    Line Input #f, raw
    Close #f

    Dim a As Variant, b As Variant, c As Variant, d As Variant
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b, c, d
    Close #f
    WriteInputCvErr = raw & "|" & CStr(IsError(a)) & ":" & CStr(a) & "," & CStr(IsError(b)) & ":" & CStr(b) & "," & CStr(c) & "," & CStr(IsNull(d))
End Function

Public Function WriteInputEmpty(ByVal root As String) As String
    Dim p As String
    p = root & "\empty.txt"
    Dim f As Integer
    f = FreeFile
    Open p For Output As #f
    Write #f, Null, Empty
    Write #f, Empty, Null
    Write #f, "a", Empty, "b"
    Write #f, Empty
    Close #f

    Dim hexOut As String
    hexOut = ReadAllBytesHexLoop(p)

    Dim v1 As Variant, v2 As Variant, v3 As Variant
    Dim out As String
    f = FreeFile
    Open p For Input As #f
    Input #f, v1, v2
    out = hexOut & "|r1=" & TypeName(v1) & "," & TypeName(v2)
    Input #f, v1, v2
    out = out & "|r2=" & TypeName(v1) & "," & TypeName(v2)
    Input #f, v1, v2, v3
    out = out & "|r3=" & TypeName(v1) & "," & TypeName(v2) & "," & TypeName(v3)
    Input #f, v1
    out = out & "|r4=" & TypeName(v1) & "|eof=" & CStr(EOF(f))
    On Error Resume Next
    Input #f, v1
    out = out & "|e5=" & CStr(Err.Number)
    Err.Clear
    Close #f
    WriteInputEmpty = out
End Function

Public Function Cp1252PrintGetRoundTrip(ByVal root As String) As String
    Dim p1 As String, p2 As String
    p1 = root & "\cp1.txt"
    p2 = root & "\cp2.txt"
    Dim f As Integer
    f = FreeFile
    Open p1 For Output As #f
    Print #f, "caf" & ChrW(233);
    Close #f

    Dim hex1 As String
    hex1 = ReadAllBytesHexLoop(p1)

    Dim s1 As String
    f = FreeFile
    Open p1 For Binary As #f
    s1 = Space$(LOF(f))
    Get #f, 1, s1
    Close #f

    Dim putStr As String
    putStr = "Jos" & ChrW(233) & vbCrLf
    f = FreeFile
    Open p2 For Binary As #f
    Put #f, 1, putStr
    Close #f

    Dim ln As String
    f = FreeFile
    Open p2 For Input As #f
    Line Input #f, ln
    Close #f

    Cp1252PrintGetRoundTrip = hex1 & "|" & CStr(Len(s1)) & ":" & CStr(AscW(Mid$(s1, 4, 1))) & "|" & CStr(Len(ln)) & ":" & CStr(AscW(Mid$(ln, 4, 1)))
End Function

Public Function All256BytesStringRoundTrip(ByVal root As String) As String
    Dim p1 As String, p2 As String
    p1 = root & "\b256_in.bin"
    p2 = root & "\b256_out.bin"
    Dim f As Integer
    f = FreeFile
    Open p1 For Binary As #f
    Dim arr(0 To 255) As Byte
    Dim i As Long
    For i = 0 To 255
        arr(i) = CByte(i)
    Next i
    Put #f, 1, arr
    Close #f

    Dim s As String
    f = FreeFile
    Open p1 For Binary As #f
    s = Space$(256)
    Get #f, 1, s
    Close #f

    f = FreeFile
    Open p2 For Binary As #f
    Put #f, 1, s
    Close #f

    Dim back(0 To 255) As Byte
    f = FreeFile
    Open p2 For Binary As #f
    Get #f, 1, back
    Close #f

    Dim diffs As Long
    Dim diffList As String
    diffs = 0
    diffList = ""
    For i = 0 To 255
        If back(i) <> i Then
            diffs = diffs + 1
            If Len(diffList) > 0 Then diffList = diffList & ","
            diffList = diffList & Hex$(i) & "->" & Hex$(back(i))
        End If
    Next i
    All256BytesStringRoundTrip = "diffs=" & CStr(diffs) & "|c1=" & Hex$(back(&H81)) & "," & Hex$(back(&H8D)) & "," & Hex$(back(&H8F)) & "," & Hex$(back(&H90)) & "," & Hex$(back(&H9D)) & "|list=" & diffList
End Function

Public Function UdtFixedStringArrayPutGet(ByVal root As String) As String
    Dim p1 As String, p2 As String
    p1 = root & "\audt.bin"
    p2 = root & "\audt.rnd"
    Dim a As ArrUdt, b As ArrUdt, c As ArrUdt
    a.x(1) = "AB"
    a.x(2) = "CD"
    a.y = 123

    Dim f As Integer
    f = FreeFile
    Open p1 For Binary As #f
    Put #f, 1, a
    Dim lofv As Long
    lofv = LOF(f)
    Get #f, 1, b
    Close #f

    f = FreeFile
    Open p2 For Random As #f Len = 6
    Put #f, 1, a
    Get #f, 1, c
    Close #f

    UdtFixedStringArrayPutGet = CStr(lofv) & "|" & ReadAllBytesHexLoop(p1) & "|" & b.x(1) & "," & b.x(2) & "," & CStr(b.y) & "|" & c.x(1) & "," & c.x(2) & "," & CStr(c.y)
End Function

Public Function RandomGetShortLenError(ByVal root As String) As String
    Dim p As String
    p = root & "\short.dat"
    WriteRawBytes p, "A" & Chr$(0)
    Dim f As Integer
    f = FreeFile
    Open p For Random As #f Len = 2
    Dim r As ShortCheckRec
    r.y = 99
    On Error Resume Next
    Get #f, 1, r
    Dim errNum As Long
    errNum = Err.Number
    Err.Clear
    On Error GoTo 0
    Close #f
    RandomGetShortLenError = CStr(errNum) & "|" & CStr(r.x) & "|" & CStr(r.y)
End Function

Public Function AccessWriteAndOutputErrors(ByVal root As String) As String
    Dim p As String
    p = root & "\wo.bin"
    WriteRawBytes p, "ABCD"
    Dim f As Integer
    f = FreeFile
    Open p For Binary Access Write As #f
    Dim b As Byte
    On Error Resume Next
    Get #f, 1, b
    Dim eGet As Long
    eGet = Err.Number
    Err.Clear
    On Error GoTo 0
    Close #f

    Dim p2 As String
    p2 = root & "\out.txt"
    f = FreeFile
    Open p2 For Output As #f
    On Error Resume Next
    Dim s2 As String
    s2 = Input$(1, #f)
    Dim eOut As Long
    eOut = Err.Number
    Err.Clear
    On Error GoTo 0
    Close #f
    AccessWriteAndOutputErrors = "get=" & CStr(eGet) & ",b=" & CStr(b) & "|out=" & CStr(eOut)
End Function

Public Function BinaryPutGetVariantTypes(ByVal root As String) As String
    Dim p As String
    p = root & "\vars.bin"
    Dim f As Integer
    f = FreeFile
    Open p For Binary As #f
    Dim v0 As Variant, v1 As Variant, v2 As Variant, v3 As Variant, v4 As Variant
    Dim v5 As Variant, v6 As Variant, v7 As Variant, v8 As Variant, v9 As Variant, v10 As Variant
    v1 = Null
    v2 = CInt(-123)
    v3 = CLng(123456)
    v4 = CSng(1.5)
    v5 = CDbl(2.75)
    v6 = CCur(9.25)
    v7 = DateSerial(2024, 5, 6)
    v8 = "hello"
    v9 = True
    v10 = CByte(200)
    Put #f, , v0: Put #f, , v1: Put #f, , v2: Put #f, , v3: Put #f, , v4
    Put #f, , v5: Put #f, , v6: Put #f, , v7: Put #f, , v8: Put #f, , v9: Put #f, , v10
    Dim sz As Long: sz = LOF(f)
    Close #f

    Dim r0 As Variant, r1 As Variant, r2 As Variant, r3 As Variant, r4 As Variant
    Dim r5 As Variant, r6 As Variant, r7 As Variant, r8 As Variant, r9 As Variant, r10 As Variant
    f = FreeFile
    Open p For Binary Access Read As #f
    Get #f, 1, r0: Get #f, , r1: Get #f, , r2: Get #f, , r3: Get #f, , r4
    Get #f, , r5: Get #f, , r6: Get #f, , r7: Get #f, , r8: Get #f, , r9: Get #f, , r10
    Close #f
    BinaryPutGetVariantTypes = CStr(sz) & "|" & VarType(r0) & "," & VarType(r1) & "," & _
        VarType(r2) & ":" & r2 & "," & VarType(r3) & ":" & r3 & "," & _
        VarType(r4) & ":" & r4 & "," & VarType(r5) & ":" & r5 & "," & _
        VarType(r6) & ":" & r6 & "," & VarType(r7) & ":" & Year(r7) & "-" & Month(r7) & "-" & Day(r7) & "," & _
        VarType(r8) & ":" & r8 & "," & VarType(r9) & ":" & CStr(r9) & "," & VarType(r10) & ":" & r10
End Function

Public Function BinaryPutGetNestedUdt(ByVal root As String) As String
    Dim p As String
    p = root & "\nested.bin"
    Dim w As OuterRec, r As OuterRec
    w.hdr.code = 42
    w.hdr.label = "AB"
    w.note = "long-note"
    w.tail = 250
    Dim f As Integer
    f = FreeFile
    Open p For Binary As #f
    Put #f, 1, w
    Dim sz As Long: sz = LOF(f)
    Close #f
    f = FreeFile
    Open p For Binary Access Read As #f
    Get #f, 1, r
    Close #f
    BinaryPutGetNestedUdt = CStr(sz) & "|" & CStr(r.hdr.code) & "|[" & r.hdr.label & "]|" & r.note & "|" & CStr(r.tail)
End Function

Public Function SeekLocLofAcrossModes(ByVal root As String) As String
    Dim p As String
    p = root & "\seek.bin"
    Dim f As Integer
    f = FreeFile
    Open p For Binary As #f
    Dim s As String: s = "ABCDEFGH"
    Put #f, 1, s
    Dim sAfterPut As Long: sAfterPut = Seek(f)
    Dim lAfterPut As Long: lAfterPut = Loc(f)
    Seek #f, 3
    Dim sAfterSeek As Long: sAfterSeek = Seek(f)
    Dim lAfterSeek As Long: lAfterSeek = Loc(f)
    Dim chunk As String: chunk = Space$(2)
    Get #f, , chunk
    Dim e1 As Boolean: e1 = EOF(f)
    Seek #f, 9
    Dim b As Byte
    Get #f, , b
    Dim e2 As Boolean: e2 = EOF(f)
    Close #f
    SeekLocLofAcrossModes = sAfterPut & "," & lAfterPut & "|" & sAfterSeek & "," & lAfterSeek & "|" & chunk & "|" & CStr(e1) & "," & CStr(e2) & "," & b
End Function

Public Function InputCsvQuotesAndSpecials(ByVal root As String) As String
    Dim p As String
    p = root & "\csv.txt"
    Dim f As Integer
    f = FreeFile
    Open p For Output As #f
    Write #f, "a,b", "say ""hi""", -42, 3.5, True, False, Null, DateSerial(2024, 5, 6)
    Close #f
    Dim v1 As Variant, v2 As Variant, v3 As Variant, v4 As Variant
    Dim v5 As Variant, v6 As Variant, v7 As Variant, v8 As Variant
    f = FreeFile
    Open p For Input As #f
    Input #f, v1, v2, v3, v4, v5, v6, v7, v8
    Dim atEof As Boolean: atEof = EOF(f)
    Close #f
    InputCsvQuotesAndSpecials = v1 & "|" & v2 & "|" & v3 & "|" & v4 & "|" & CStr(v5) & "," & CStr(v6) & "," & CStr(IsNull(v7)) & "|" & Year(v8) & "-" & Month(v8) & "-" & Day(v8) & "|eof=" & CStr(atEof)
End Function

Public Function FileCopyResetAndFreeFileRanges(ByVal root As String) As String
    Dim p1 As String, p2 As String
    p1 = root & "\src.bin"
    p2 = root & "\dst.bin"
    WriteRawBytes p1, "HelloWorld"
    FileCopy p1, p2
    Dim fl As Long: fl = FileLen(p2)
    Dim aDir As Long: aDir = (GetAttr(root) And vbDirectory)
    Dim aFile As Long: aFile = (GetAttr(p2) And vbDirectory)
    Dim fLow1 As Integer, fLow2 As Integer, fHi1 As Integer, fHi2 As Integer
    fLow1 = FreeFile(0)
    Open p1 For Binary Access Read As #fLow1
    fLow2 = FreeFile(0)
    fHi1 = FreeFile(1)
    Open p2 For Binary Access Read As #fHi1
    fHi2 = FreeFile(1)
    Reset
    Dim afterResetLow As Integer: afterResetLow = FreeFile(0)
    Dim afterResetHi As Integer: afterResetHi = FreeFile(1)
    FileCopyResetAndFreeFileRanges = fl & "|" & ReadAllHex(p2) & "|dir=" & aDir & ",file=" & aFile & "|ff=" & fLow1 & "," & fLow2 & "," & fHi1 & "," & fHi2 & "|reset=" & afterResetLow & "," & afterResetHi
End Function

Public Function BinaryPutGetByteArrayAndFixedString(ByVal root As String) As String
    Dim p As String
    p = root & "\bytes.bin"
    Dim src(1 To 4) As Byte
    src(1) = &H41: src(2) = &H0: src(3) = &H7F: src(4) = &HFF
    Dim fs As String * 6
    fs = "Hi"
    Dim f As Integer
    f = FreeFile
    Open p For Binary As #f
    Put #f, 1, src
    Put #f, , fs
    Dim totalLen As Long: totalLen = LOF(f)
    Close #f

    Dim dst(1 To 4) As Byte
    Dim fs2 As String * 6
    f = FreeFile
    Open p For Binary Access Read As #f
    Get #f, 1, dst
    Get #f, , fs2
    Close #f
    BinaryPutGetByteArrayAndFixedString = CStr(totalLen) & "|" & CStr(dst(1)) & "," & CStr(dst(2)) & "," & CStr(dst(3)) & "," & CStr(dst(4)) & "|[" & fs2 & "]|" & ReadAllHex(p)
End Function

Public Function BinaryPutGetSingleLongLongAndNull(ByVal root As String) As String
    Dim p As String
    p = root & "\sgl_ll.bin"
    Dim sgl As Single: sgl = 1.5!
    Dim ll As LongLong: ll = 900000000000^
    Dim vEmpty As Variant, vNull As Variant, vSgl As Variant, vLl As Variant
    vNull = Null
    vSgl = 2.25!
    vLl = -123456789012^
    Dim f As Integer
    f = FreeFile
    Open p For Binary As #f
    Put #f, 1, sgl
    Put #f, , ll
    Put #f, , vEmpty
    Put #f, , vNull
    Put #f, , vSgl
    Put #f, , vLl
    Dim sz As Long: sz = LOF(f)
    Close #f

    Dim sgl2 As Single, ll2 As LongLong
    Dim gEmpty As Variant, gNull As Variant, gSgl As Variant, gLl As Variant
    f = FreeFile
    Open p For Binary Access Read As #f
    Get #f, 1, sgl2
    Get #f, , ll2
    Get #f, , gEmpty
    Get #f, , gNull
    Get #f, , gSgl
    Get #f, , gLl
    Close #f
    BinaryPutGetSingleLongLongAndNull = CStr(sz) & "|" & CStr(sgl2) & "|" & CStr(ll2) & "|" & _
        CStr(VarType(gEmpty)) & "," & CStr(VarType(gNull)) & "," & CStr(VarType(gSgl)) & ":" & CStr(gSgl) & "," & CStr(VarType(gLl)) & ":" & CStr(gLl)
End Function

Public Function InputLineRewindSeekAndEof(ByVal root As String) As String
    Dim p As String
    p = root & "\lines.txt"
    Dim f As Integer
    f = FreeFile
    Open p For Output As #f
    Print #f, "first"
    Print #f, ""
    Print #f, "third  "
    Close #f

    Dim l1 As String, l2 As String, l3 As String, lAgain As String
    f = FreeFile
    Open p For Input As #f
    Line Input #f, l1
    Line Input #f, l2
    Dim eMid As Boolean: eMid = EOF(f)
    Line Input #f, l3
    Dim eEnd As Boolean: eEnd = EOF(f)
    Seek #f, 1
    Dim eRew As Boolean: eRew = EOF(f)
    Line Input #f, lAgain
    Close #f
    InputLineRewindSeekAndEof = "[" & l1 & "]|[" & l2 & "]|[" & l3 & "]|" & CStr(eMid) & "," & CStr(eEnd) & "," & CStr(eRew) & "|[" & lAgain & "]"
End Function

Public Function SetAttrAndFileDateTime(ByVal root As String) As String
    Dim p As String
    p = root & "\attr.txt"
    WriteRawBytes p, "abc"
    SetAttr p, vbReadOnly
    Dim aRo As Long: aRo = (GetAttr(p) And vbReadOnly)
    SetAttr p, vbNormal
    Dim aNorm As Long: aNorm = (GetAttr(p) And vbReadOnly)
    Dim dt As Variant: dt = FileDateTime(p)
    SetAttrAndFileDateTime = "ro=" & CStr(aRo) & "|norm=" & CStr(aNorm) & "|isDate=" & CStr(IsDate(dt)) & "|vt=" & CStr(VarType(dt))
End Function

Public Function BinaryPutGetVariantModuleAndUdt(ByVal root As String) As String
    Dim p1 As String, p2 As String, p3 As String, p4 As String, p5 As String
    p1 = root & "\mv.bin"
    p2 = root & "\rv.bin"
    p3 = root & "\rec.bin"
    p4 = root & "\arr.bin"
    p5 = root & "\fn.bin"

    modVar = CLng(65544)
    Dim f As Integer
    f = FreeFile: Open p1 For Binary As #f: Put #f, 1, FileIoScenarios.modVar: Close #f
    Dim g1 As Variant
    f = FreeFile: Open p1 For Binary Access Read As #f: Get #f, 1, g1: Close #f

    Dim r As VarFieldRec, r2 As VarFieldRec
    r.v = "hi": r.n = 42
    f = FreeFile: Open p2 For Binary As #f: Put #f, 1, r.v: Close #f
    Dim g2 As Variant
    f = FreeFile: Open p2 For Binary Access Read As #f: Get #f, 1, g2: Close #f

    f = FreeFile: Open p3 For Binary As #f: Put #f, 1, r: Close #f
    f = FreeFile: Open p3 For Binary Access Read As #f: Get #f, 1, r2: Close #f

    Dim va(1 To 2) As Variant, vb2(1 To 2) As Variant
    va(1) = CInt(7): va(2) = "ok"
    f = FreeFile: Open p4 For Binary As #f: Put #f, 1, va: Close #f
    f = FreeFile: Open p4 For Binary Access Read As #f: Get #f, 1, vb2: Close #f

    f = FreeFile: Open p5 For Binary As #f: Put #f, 1, MakeVarValue(): Close #f
    Dim g5 As Variant
    f = FreeFile: Open p5 For Binary Access Read As #f: Get #f, 1, g5: Close #f

    BinaryPutGetVariantModuleAndUdt = ReadAllHex(p1) & ":" & VarType(g1) & ":" & CStr(g1) & "|" & _
        ReadAllHex(p2) & ":" & VarType(g2) & ":" & CStr(g2) & "|" & _
        ReadAllHex(p3) & ":" & VarType(r2.v) & ":" & CStr(r2.v) & ":" & CStr(r2.n) & "|" & _
        ReadAllHex(p4) & ":" & VarType(vb2(1)) & ":" & CStr(vb2(1)) & "," & VarType(vb2(2)) & ":" & CStr(vb2(2)) & "|" & _
        ReadAllHex(p5) & ":" & VarType(g5) & ":" & CStr(g5)
End Function

Public Function BinaryGetIndexSideEffectOnce(ByVal root As String) As String
    Dim p As String: p = root & "\tick.bin"
    Dim w As Long: w = 98765
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f: Put #f, 1, w: Close #f

    Dim holder As TickHolder
    tickCount = 0
    f = FreeFile: Open p For Binary Access Read As #f
    Get #f, 1, holder.items(BumpTick()).n
    Close #f
    BinaryGetIndexSideEffectOnce = "ticks=" & CStr(tickCount) & "|v=" & CStr(holder.items(1).n) & "," & CStr(holder.items(2).n) & "," & CStr(holder.items(3).n)
End Function

Public Function BinaryPutGetNestedUdtArrays(ByVal root As String) As String
    Dim p As String: p = root & "\narr.bin"
    Dim src(1 To 2) As OuterRec, dst(1 To 2) As OuterRec
    src(1).hdr.code = 11: src(1).hdr.label = "ONE ": src(1).note = "alpha": src(1).tail = 5
    src(2).hdr.code = 22: src(2).hdr.label = "TWO ": src(2).note = "beta-long": src(2).tail = 9
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f: Put #f, 1, src: Dim sz As Long: sz = LOF(f): Close #f
    f = FreeFile: Open p For Binary Access Read As #f: Get #f, 1, dst: Close #f
    BinaryPutGetNestedUdtArrays = CStr(sz) & "|" & CStr(dst(1).hdr.code) & ":" & Trim$(dst(1).hdr.label) & ":" & dst(1).note & ":" & CStr(dst(1).tail) & "|" & _
        CStr(dst(2).hdr.code) & ":" & Trim$(dst(2).hdr.label) & ":" & dst(2).note & ":" & CStr(dst(2).tail)
End Function

Public Function FileCopyLargeMultiChunk(ByVal root As String) As String
    Dim p1 As String, p2 As String
    p1 = root & "\big1.bin"
    p2 = root & "\big2.bin"
    Dim payload As String
    payload = String$(65536, "A") & String$(65536, "B") & String$(32768, "C")
    Dim f As Integer
    f = FreeFile: Open p1 For Binary As #f: Put #f, 1, payload: Close #f
    FileCopy p1, p2
    Dim dst As String
    dst = Space$(163840)
    f = FreeFile: Open p2 For Binary Access Read As #f: Get #f, 1, dst: Close #f
    Dim same As Boolean: same = (dst = payload)
    FileCopyLargeMultiChunk = "len=" & CStr(FileLen(p2)) & "|same=" & CStr(same) & "|edges=" & _
        Mid$(dst, 1, 1) & Mid$(dst, 65536, 1) & Mid$(dst, 65537, 1) & Mid$(dst, 131072, 1) & Mid$(dst, 131073, 1) & Mid$(dst, 163840, 1)
End Function

Public Function BinaryGetFixedUdtArraysAndErase(ByVal root As String) As String
    Dim p1 As String: p1 = root & "\fudt1.bin"
    Dim p2 As String: p2 = root & "\fudt2.bin"
    Dim par As AuditParent, h1 As AuditHeader, h2 As AuditHeader
    Dim f As Integer
    par.a(2).v = 37
    f = FreeFile: Open p1 For Binary As #f
    Put #f, 1, par
    Get #f, 1, par
    Get #f, 1, par.a
    Dim afterGet As Long: afterGet = par.a(2).v
    Erase par.a
    Dim afterErase As Long: afterErase = par.a(2).v
    Dim ub As Long: ub = UBound(par.a)
    Close #f

    h1.b(0) = 10: h1.b(1) = 20: h1.b(2) = 30: h1.b(3) = 40
    h1.n(1) = 111: h1.n(2) = 222
    f = FreeFile: Open p2 For Binary As #f
    Put #f, 1, h1
    Get #f, 1, h2.b
    Get #f, 1, h2
    Dim n1 As Long: n1 = h2.n(1)
    Dim n2 As Long: n2 = h2.n(2)
    Erase h2.b
    Dim b0 As Byte: b0 = h2.b(0)
    Dim ub2 As Long: ub2 = UBound(h2.b)
    Close #f
    BinaryGetFixedUdtArraysAndErase = CStr(afterGet) & "," & CStr(afterErase) & "," & CStr(ub) & "|" & _
        CStr(n1) & "," & CStr(n2) & "," & CStr(b0) & "," & CStr(ub2)
End Function

Public Function BinaryGetGlobalFixedVariantArray(ByVal root As String) As String
    Dim p As String: p = root & "\gvar.bin"
    gFixedVarArr(1) = CLng(42)
    gFixedVarArr(2) = "yes"
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Put #f, 1, gFixedVarArr
    Dim sz As Long: sz = LOF(f)
    Erase gFixedVarArr
    Get #f, 1, gFixedVarArr
    Close #f
    BinaryGetGlobalFixedVariantArray = CStr(sz) & "|" & CStr(gFixedVarArr(1)) & "|" & CStr(gFixedVarArr(2))
End Function

Public Function BinaryPutVariantExpressionsAndParenlessFn(ByVal root As String) As String
    Dim f As Integer, mv As Variant, col As New Collection
    Dim l1 As Long, l2 As Long, l3 As Long, l4 As Long, l5 As Long
    mv = CInt(7)
    col.Add CInt(9)
    f = FreeFile: Open root & "\vf1.bin" For Binary As #f: Put #f, 1, MakeVarValue: l1 = LOF(f): Close #f
    f = FreeFile: Open root & "\vf2.bin" For Binary As #f: Put #f, 1, MakeVarValue(): l2 = LOF(f): Close #f
    f = FreeFile: Open root & "\vf3.bin" For Binary As #f: Put #f, 1, (mv): l3 = LOF(f): Close #f
    f = FreeFile: Open root & "\vf4.bin" For Binary As #f: Put #f, 1, mv + 1: l4 = LOF(f): Close #f
    f = FreeFile: Open root & "\vf5.bin" For Binary As #f: Put #f, 1, col(1): l5 = LOF(f): Close #f
    BinaryPutVariantExpressionsAndParenlessFn = CStr(l1) & "|" & CStr(l2) & "|" & CStr(l3) & "|" & CStr(l4) & "|" & CStr(l5)
End Function

Public Function RandomGetShortRecordPreservesSentinelAndSeek(ByVal root As String) As String
    Dim p As String: p = root & "\shortrec.bin"
    Dim z As Long, f As Integer
    f = FreeFile: Open p For Binary As #f: Put #f, 1, z: Close #f

    Dim a(0 To 1) As Variant
    f = FreeFile: Open p For Random As #f Len = 2
    a(1) = 77
    On Error Resume Next
    Err.Clear
    Get #f, 1, a
    Dim s1 As String: s1 = CStr(Err.Number) & "," & CStr(VarType(a(1))) & "," & CStr(Seek(f))
    Close #f

    f = FreeFile: Open p For Random As #f Len = 3
    a(1) = 77
    Err.Clear
    Get #f, 1, a
    Dim s2 As String: s2 = CStr(Err.Number) & "," & CStr(VarType(a(1))) & "," & CStr(Seek(f))
    Close #f

    Dim r(0 To 1) As AuditShortVarRec
    f = FreeFile: Open p For Random As #f Len = 2
    r(1).v = 77
    Err.Clear
    Get #f, 1, r
    Dim s3 As String: s3 = CStr(Err.Number) & "," & CStr(Seek(f))
    Close #f
    On Error GoTo 0
    RandomGetShortRecordPreservesSentinelAndSeek = s1 & "|" & s2 & "|" & s3
End Function

Public Function BinaryUdtDynamicNestedUdtArray(ByVal root As String) As String
    Dim p As String: p = root & "\udtdyn.bin"
    Dim o1 As DynParentRec, o2 As DynParentRec
    ReDim o1.items(1 To 2)
    o1.items(1).x = 11: o1.items(1).s = "AB"
    o1.items(2).x = 22: o1.items(2).s = "CD"
    Dim empty1 As DynParentRec, empty2 As DynParentRec
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Put #f, 1, o1
    Put #f, , empty1
    Dim sz As Long: sz = LOF(f)
    Close #f

    f = FreeFile: Open p For Binary Access Read As #f
    Get #f, 1, o2
    Get #f, , empty2
    Close #f
    Dim eEmpty As Long
    On Error Resume Next
    Err.Clear
    Dim ub As Long: ub = UBound(empty2.items)
    eEmpty = Err.Number
    On Error GoTo 0
    BinaryUdtDynamicNestedUdtArray = CStr(sz) & "|" & LBound(o2.items) & ".." & UBound(o2.items) & ":" & _
        o2.items(1).x & o2.items(1).s & "," & o2.items(2).x & o2.items(2).s & "|emptyErr=" & CStr(eEmpty) & "|" & ReadAllHex(p)
End Function

Public Function BinaryVariantErrorAndDecimal(ByVal root As String) As String
    Dim p As String: p = root & "\var_ed.bin"
    Dim vErr As Variant, vDecPos As Variant, vDecNeg As Variant
    vErr = CVErr(2042)
    vDecPos = CDec("12.345")
    vDecNeg = CDec("-98765432109876543210.1234")
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Put #f, 1, vErr
    Put #f, , vDecPos
    Put #f, , vDecNeg
    Dim sz As Long: sz = LOF(f)
    Close #f

    Dim rErr As Variant, rDecPos As Variant, rDecNeg As Variant
    f = FreeFile: Open p For Binary Access Read As #f
    Get #f, 1, rErr
    Get #f, , rDecPos
    Get #f, , rDecNeg
    Close #f
    BinaryVariantErrorAndDecimal = CStr(sz) & "|" & VarType(rErr) & ":" & CLng(rErr) & "|" & _
        VarType(rDecPos) & ":" & CStr(rDecPos) & "|" & VarType(rDecNeg) & ":" & CStr(rDecNeg)
End Function

Public Function BinaryVariantNestedArrays(ByVal root As String) As String
    Dim p As String: p = root & "\var_arr.bin"
    Dim la(1 To 2) As Long: la(1) = 10: la(2) = 20
    Dim sa(0 To 1, 1 To 2) As String
    sa(0, 1) = "a": sa(0, 2) = "bb": sa(1, 1) = "ccc": sa(1, 2) = ""
    Dim va(1 To 2) As Variant: va(1) = CVErr(2007): va(2) = CDec("3.5")
    Dim v1 As Variant, v2 As Variant, v3 As Variant
    v1 = la: v2 = sa: v3 = va
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Put #f, 1, v1
    Put #f, , v2
    Put #f, , v3
    Dim sz As Long: sz = LOF(f)
    Close #f

    Dim r1 As Variant, r2 As Variant, r3 As Variant
    f = FreeFile: Open p For Binary Access Read As #f
    Get #f, 1, r1
    Get #f, , r2
    Get #f, , r3
    Close #f
    BinaryVariantNestedArrays = CStr(sz) & "|" & TypeName(r1) & ":" & LBound(r1) & ".." & UBound(r1) & ":" & r1(1) & "," & r1(2) & "|" & _
        TypeName(r2) & ":" & LBound(r2, 1) & ".." & UBound(r2, 1) & "," & LBound(r2, 2) & ".." & UBound(r2, 2) & ":" & r2(0, 1) & "/" & r2(0, 2) & "/" & r2(1, 1) & "/" & r2(1, 2) & "|" & _
        TypeName(r3) & ":" & VarType(r3(1)) & ":" & CLng(r3(1)) & "," & VarType(r3(2)) & ":" & CStr(r3(2))
End Function

Public Function BinaryUdtDynamicStringAndVariantArray(ByVal root As String) As String
    Dim p As String: p = root & "\udtmixed.bin"
    Dim m1 As DynMixedRec, m2 As DynMixedRec
    ReDim m1.words(2 To 3)
    m1.words(2) = "hello": m1.words(3) = "world"
    ReDim m1.vals(0 To 1)
    m1.vals(0) = CInt(9): m1.vals(1) = CDec("4.25")
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Put #f, 1, m1
    Dim sz As Long: sz = LOF(f)
    Close #f

    f = FreeFile: Open p For Binary Access Read As #f
    Get #f, 1, m2
    Close #f
    BinaryUdtDynamicStringAndVariantArray = CStr(sz) & "|" & LBound(m2.words) & ".." & UBound(m2.words) & ":" & m2.words(2) & "," & m2.words(3) & "|" & _
        LBound(m2.vals) & ".." & UBound(m2.vals) & ":" & VarType(m2.vals(0)) & ":" & m2.vals(0) & "," & VarType(m2.vals(1)) & ":" & CStr(m2.vals(1))
End Function

Public Function RandomModeVariantErrorDecimalArray(ByVal root As String) As String
    Dim p As String: p = root & "\rnd_var.bin"
    Dim v1 As Variant, v2 As Variant, v3 As Variant
    v1 = CVErr(2029)
    v2 = CDec("-0.005")
    Dim ba(1 To 3) As Byte: ba(1) = 5: ba(2) = 10: ba(3) = 15
    v3 = ba
    Dim f As Integer
    f = FreeFile: Open p For Random As #f Len = 64
    Put #f, 1, v1
    Put #f, 2, v2
    Put #f, 3, v3
    Close #f

    Dim g1 As Variant, g2 As Variant, g3 As Variant
    f = FreeFile: Open p For Random As #f Len = 64
    Get #f, 3, g3
    Get #f, 1, g1
    Get #f, 2, g2
    Close #f
    RandomModeVariantErrorDecimalArray = VarType(g1) & ":" & CLng(g1) & "|" & VarType(g2) & ":" & CStr(g2) & "|" & _
        TypeName(g3) & ":" & g3(1) & "," & g3(2) & "," & g3(3)
End Function

Public Function BinaryUdt2DFixedAndDynamicArrays(ByVal root As String) As String
    Dim p As String: p = root & "\mat.bin"
    Dim w As MatrixRec, r As MatrixRec
    Dim i As Long, j As Long
    For i = 1 To 2
        For j = 1 To 3
            w.g(i, j) = i * 10 + j
        Next j
    Next i
    ReDim w.d(0 To 1, 2 To 3)
    w.d(0, 2) = 101: w.d(0, 3) = 102
    w.d(1, 2) = 201: w.d(1, 3) = 202
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Put #f, 1, w
    Dim sz As Long: sz = LOF(f)
    Close #f

    f = FreeFile: Open p For Binary Access Read As #f
    Get #f, 1, r
    Close #f
    BinaryUdt2DFixedAndDynamicArrays = CStr(sz) & "|" & ReadAllHex(p) & "|" & _
        r.g(1, 1) & "," & r.g(1, 2) & "," & r.g(1, 3) & "," & r.g(2, 1) & "," & r.g(2, 2) & "," & r.g(2, 3) & "|" & _
        LBound(r.d, 1) & ".." & UBound(r.d, 1) & "," & LBound(r.d, 2) & ".." & UBound(r.d, 2) & ":" & _
        r.d(0, 2) & "," & r.d(0, 3) & "," & r.d(1, 2) & "," & r.d(1, 3)
End Function

Public Function BinaryStringGetShorterLongerAndEmpty(ByVal root As String) As String
    Dim p As String: p = root & "\strget.bin"
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Dim src As String: src = "ABCDE"
    Put #f, 1, src
    Dim emptyS As String: emptyS = ""
    Put #f, , emptyS
    Dim lofAfterEmpty As Long: lofAfterEmpty = LOF(f)
    Close #f

    f = FreeFile: Open p For Binary Access Read As #f
    Dim z As String: z = ""
    Get #f, 1, z
    Dim p0 As Long: p0 = Seek(f)
    Dim s2 As String: s2 = Space$(2)
    Get #f, , s2
    Dim p1 As Long: p1 = Seek(f)
    Dim s5 As String: s5 = "xxxxx"
    Get #f, , s5
    Dim p2 As Long: p2 = Seek(f)
    Dim e2 As Boolean: e2 = EOF(f)
    Close #f
    BinaryStringGetShorterLongerAndEmpty = CStr(lofAfterEmpty) & "|" & CStr(p0) & "|" & s2 & ":" & CStr(p1) & "|[" & s5 & "]:" & CStr(p2) & ":" & CStr(e2)
End Function

Public Function PrintTabSpcAndTrailingSemicolon(ByVal root As String) As String
    Dim p As String: p = root & "\tabspc.txt"
    Dim f As Integer
    f = FreeFile: Open p For Output As #f
    Print #f, "A"; Tab(8); "B"; Spc(3); "C";
    Print #f, "D"
    Print #f, "X", "Y"
    Close #f
    PrintTabSpcAndTrailingSemicolon = ReadAllHex(p)
End Function

Public Function InputTypedVarsAndCoercions(ByVal root As String) As String
    Dim p As String: p = root & "\typed.txt"
    Dim f As Integer
    f = FreeFile: Open p For Output As #f
    Write #f, 123, 4.5, True, "hi", DateSerial(2024, 2, 29), CCur(19.95)
    Close #f

    Dim iv As Integer, dv As Double, bv As Boolean, sv As String, dtv As Date, cv As Currency
    f = FreeFile: Open p For Input As #f
    Input #f, iv, dv, bv, sv, dtv, cv
    Dim atEof As Boolean: atEof = EOF(f)
    Close #f
    InputTypedVarsAndCoercions = CStr(iv) & "|" & CStr(dv) & "|" & CStr(bv) & "|" & sv & "|" & _
        Year(dtv) & "-" & Month(dtv) & "-" & Day(dtv) & "|" & CStr(cv) & "|eof=" & CStr(atEof)
End Function

Public Function FileAttrModeAndOpenErrors(ByVal root As String) As String
    Dim p As String: p = root & "\modes.txt"
    Dim f As Integer
    Dim mOut As Long, mApp As Long, mIn As Long, mBin As Long, mRnd As Long
    f = FreeFile: Open p For Output As #f: mOut = FileAttr(f, 1): Close #f
    f = FreeFile: Open p For Append As #f: mApp = FileAttr(f, 1): Close #f
    f = FreeFile: Open p For Input As #f: mIn = FileAttr(f, 1): Close #f
    f = FreeFile: Open p For Binary As #f: mBin = FileAttr(f, 1): Close #f
    f = FreeFile: Open p For Random As #f Len = 16: mRnd = FileAttr(f, 1): Close #f

    Dim e55 As Long, e54 As Long, e53 As Long, e75mk As Long, e75rm As Long
    Dim dSub As String: dSub = root & "\nonempty"
    MkDir dSub
    WriteRawBytes dSub & "\f.txt", "x"
    On Error Resume Next
    f = FreeFile: Open p For Output As #f
    Err.Clear: Open p For Input As #f: e55 = Err.Number
    Dim b As Byte
    Err.Clear: Get #f, 1, b: e54 = Err.Number
    Close #f
    Err.Clear: Kill root & "\no_such_file.xyz": e53 = Err.Number
    Err.Clear: MkDir dSub: e75mk = Err.Number
    Err.Clear: RmDir dSub: e75rm = Err.Number
    On Error GoTo 0
    FileAttrModeAndOpenErrors = CStr(mIn) & "," & CStr(mOut) & "," & CStr(mRnd) & "," & CStr(mApp) & "," & CStr(mBin) & _
        "|e=" & CStr(e55) & "," & CStr(e54) & "," & CStr(e53) & "," & CStr(e75mk) & "," & CStr(e75rm)
End Function

Public Function BinaryPutGetNegativeAndSpecialFloats(ByVal root As String) As String
    Dim p As String: p = root & "\floats.bin"
    Dim sngNeg As Single: sngNeg = -0.125!
    Dim dblSmall As Double: dblSmall = 1E-30
    Dim dblBig As Double: dblBig = -1E+30
    Dim curNeg As Currency: curNeg = CCur(-123456.7891)
    Dim dtEarly As Date: dtEarly = DateSerial(1890, 6, 15) + TimeSerial(18, 30, 0)
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Put #f, 1, sngNeg
    Put #f, , dblSmall
    Put #f, , dblBig
    Put #f, , curNeg
    Put #f, , dtEarly
    Dim sz As Long: sz = LOF(f)
    Close #f

    Dim rs As Single, rd1 As Double, rd2 As Double, rc As Currency, rdt As Date
    f = FreeFile: Open p For Binary Access Read As #f
    Get #f, 1, rs
    Get #f, , rd1
    Get #f, , rd2
    Get #f, , rc
    Get #f, , rdt
    Close #f
    BinaryPutGetNegativeAndSpecialFloats = CStr(sz) & "|" & ReadAllHex(p) & "|" & _
        CStr(rs) & "|" & CStr(rd1) & "|" & CStr(rd2) & "|" & CStr(rc) & "|" & _
        Year(rdt) & "-" & Month(rdt) & "-" & Day(rdt) & " " & Hour(rdt) & ":" & Minute(rdt)
End Function

Public Function RandomModeDefaultLenAndImplicitRecordAdvance(ByVal root As String) As String
    Dim p As String: p = root & "\rnd128.dat"
    Dim a As ShortCheckRec, b As ShortCheckRec, c As ShortCheckRec
    a.x = 11: a.y = 111
    b.x = 22: b.y = 222
    c.x = 44: c.y = 444
    Dim f As Integer
    f = FreeFile: Open p For Random As #f
    Put #f, , a
    Dim p1 As Long: p1 = Seek(f): Dim l1 As Long: l1 = Loc(f)
    Put #f, , b
    Dim p2 As Long: p2 = Seek(f): Dim l2 As Long: l2 = Loc(f)
    Put #f, 4, c
    Dim sz As Long: sz = LOF(f)
    Dim p4 As Long: p4 = Seek(f): Dim l4 As Long: l4 = Loc(f)
    Seek #f, 1
    Dim r1 As ShortCheckRec, r2 As ShortCheckRec, r3 As ShortCheckRec, r4 As ShortCheckRec
    Get #f, , r1
    Get #f, , r2
    Get #f, , r3
    Get #f, , r4
    Dim atEof As Boolean: atEof = EOF(f)
    Close #f
    RandomModeDefaultLenAndImplicitRecordAdvance = CStr(sz) & "|p=" & p1 & "/" & l1 & "," & p2 & "/" & l2 & "," & p4 & "/" & l4 & _
        "|r=" & r1.x & ":" & r1.y & "," & r2.x & ":" & r2.y & "," & r3.x & ":" & r3.y & "," & r4.x & ":" & r4.y & "|eof=" & CStr(atEof)
End Function

Public Function BinaryDynamicArrayEmptyAndNegativeBounds(ByVal root As String) As String
    Dim p As String: p = root & "\dynarr.bin"
    Dim b() As Integer
    ReDim b(-3 To -1)
    b(-3) = -30: b(-2) = -20: b(-1) = -10
    Dim vEmpty As Variant, vNeg As Variant
    Dim emptyArr() As Long
    vEmpty = emptyArr
    vNeg = b
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Put #f, 1, vEmpty
    Put #f, , vNeg
    Dim sz As Long: sz = LOF(f)
    Close #f

    Dim rEmpty As Variant, rNeg As Variant
    f = FreeFile: Open p For Binary Access Read As #f
    Get #f, 1, rEmpty
    Get #f, , rNeg
    Close #f
    BinaryDynamicArrayEmptyAndNegativeBounds = CStr(sz) & "|" & ReadAllHex(p) & "|vt=" & VarType(rEmpty) & "," & VarType(rNeg) & _
        "|b=" & LBound(rNeg) & ".." & UBound(rNeg) & ":" & rNeg(-3) & "," & rNeg(-2) & "," & rNeg(-1)
End Function

Public Function PrintAndWriteSpecialTypesAndWidth(ByVal root As String) As String
    Dim p1 As String: p1 = root & "\pw.txt"
    Dim p2 As String: p2 = root & "\w10.txt"
    Dim f As Integer
    f = FreeFile: Open p1 For Output As #f
    Print #f, True; False; Empty; Null; CVErr(2042)
    Write #f, CByte(5), CInt(-7), CLng(9), CSng(1.25), CDbl(-2.5), CCur(3.5)
    Close #f

    f = FreeFile: Open p2 For Output As #f
    Width #f, 10
    Print #f, "12345678"; "ABCD"
    Close #f
    PrintAndWriteSpecialTypesAndWidth = ReadAllHex(p1) & "|" & ReadAllHex(p2)
End Function

Public Function LineInputLongLineAndTrailingBlankLines(ByVal root As String) As String
    Dim p As String: p = root & "\longln.txt"
    Dim f As Integer
    f = FreeFile: Open p For Output As #f
    Print #f, "first" & String$(300, "x")
    Print #f, ""
    Print #f, "last";
    Close #f

    Dim out As String: out = ""
    Dim n As Long: n = 0
    f = FreeFile: Open p For Input As #f
    Do While Not EOF(f)
        Dim ln As String
        Line Input #f, ln
        n = n + 1
        If n > 1 Then out = out & "|"
        out = out & CStr(n) & ":" & CStr(Len(ln)) & ":" & Left$(ln, 8) & ":" & CStr(EOF(f))
    Loop
    Close #f
    LineInputLongLineAndTrailingBlankLines = CStr(n) & "|" & out
End Function

Public Function BinaryPutGet3DArrayAndVariantTypedArrays(ByVal root As String) As String
    Dim p As String: p = root & "\arr3d.bin"
    Dim a() As Integer
    ReDim a(0 To 1, 1 To 2, 2 To 3)
    Dim i As Long, j As Long, k As Long
    For i = 0 To 1
        For j = 1 To 2
            For k = 2 To 3
                a(i, j, k) = i * 100 + j * 10 + k
            Next k
        Next j
    Next i
    Dim bArr(1 To 2) As Boolean: bArr(1) = True: bArr(2) = False
    Dim cArr(0 To 1) As Currency: cArr(0) = CCur(1.25): cArr(1) = CCur(-2.5)
    Dim v3 As Variant: v3 = a
    Dim vb As Variant: vb = bArr
    Dim vc As Variant: vc = cArr
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Put #f, 1, v3
    Put #f, , vb
    Put #f, , vc
    Dim sz As Long: sz = LOF(f)
    Close #f

    Dim r3 As Variant, rb As Variant, rc As Variant
    f = FreeFile: Open p For Binary Access Read As #f
    Get #f, 1, r3
    Get #f, , rb
    Get #f, , rc
    Close #f
    BinaryPutGet3DArrayAndVariantTypedArrays = CStr(sz) & "|" & ReadAllHex(p) & "|" & _
        LBound(r3, 1) & ".." & UBound(r3, 1) & "," & LBound(r3, 2) & ".." & UBound(r3, 2) & "," & LBound(r3, 3) & ".." & UBound(r3, 3) & ":" & _
        r3(0, 1, 2) & "," & r3(1, 2, 3) & "|" & CStr(rb(1)) & "," & CStr(rb(2)) & "|" & CStr(rc(0)) & "," & CStr(rc(1))
End Function

Public Function BinaryPutOverwriteMiddlePreservesTail(ByVal root As String) As String
    Dim p As String: p = root & "\mid.bin"
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Dim initS As String: initS = "ABCDEFGHIJ"
    Put #f, 1, initS
    Dim patch As String: patch = "xyz"
    Put #f, 4, patch
    Dim sk As Long: sk = Seek(f)
    Dim sz As Long: sz = LOF(f)
    Close #f
    Dim all As String: all = Space$(sz)
    f = FreeFile: Open p For Binary Access Read As #f
    Get #f, 1, all
    Close #f
    BinaryPutOverwriteMiddlePreservesTail = CStr(sz) & "|" & CStr(sk) & "|" & all & "|" & ReadAllHex(p)
End Function

Public Function AppendModeCreateSeekAndMultipleWrites(ByVal root As String) As String
    Dim p As String: p = root & "\app.txt"
    Dim f As Integer
    f = FreeFile: Open p For Append As #f
    Dim s0 As Long: s0 = Seek(f)
    Dim l0 As Long: l0 = LOF(f)
    Print #f, "line1"
    Close #f

    f = FreeFile: Open p For Append As #f
    Dim s1 As Long: s1 = Seek(f)
    Dim l1 As Long: l1 = LOF(f)
    Print #f, "line2"
    Dim l2 As Long: l2 = LOF(f)
    Close #f
    AppendModeCreateSeekAndMultipleWrites = s0 & "/" & l0 & "|" & s1 & "/" & l1 & "|" & l2 & "|" & ReadAllHex(p)
End Function

Public Function InputCharsCp1252AndPastEofError(ByVal root As String) As String
    Dim p As String: p = root & "\cp.txt"
    Dim f As Integer
    f = FreeFile: Open p For Output As #f
    Print #f, "caf" & Chr$(233) & "123";
    Close #f

    f = FreeFile: Open p For Binary Access Read As #f
    Dim a As String: a = Input$(4, #f)
    Dim sk1 As Long: sk1 = Seek(f)
    Dim b As String: b = Input$(3, #f)
    Dim atEof As Boolean: atEof = EOF(f)
    Dim e62 As Long
    On Error Resume Next
    Err.Clear
    Dim c As String: c = Input$(1, #f)
    e62 = Err.Number
    On Error GoTo 0
    Close #f
    InputCharsCp1252AndPastEofError = Len(a) & ":" & Asc(Mid$(a, 4, 1)) & "|sk=" & sk1 & "|b=" & b & "|eof=" & CStr(atEof) & "|e=" & e62
End Function

Public Function LockUnlockAndBadModeErrors(ByVal root As String) As String
    Dim p As String: p = root & "\lock.dat"
    Dim w As ShortCheckRec, r As ShortCheckRec
    w.x = 77: w.y = 888
    Dim f As Integer
    f = FreeFile: Open p For Random Access Read Write As #f Len = 8
    Lock #f, 1
    Lock #f, 2 To 4
    Put #f, 1, w
    Get #f, 1, r
    Unlock #f, 2 To 4
    Unlock #f, 1
    Close #f

    Dim ePrint As Long, ePut As Long
    f = FreeFile: Open p For Input As #f
    On Error Resume Next
    Err.Clear: Print #f, "nope": ePrint = Err.Number
    Err.Clear: Put #f, 1, w: ePut = Err.Number
    On Error GoTo 0
    Close #f
    LockUnlockAndBadModeErrors = r.x & ":" & r.y & "|e=" & ePrint & "," & ePut
End Function

Public Function InputModePastEofErrorAndLocLof(ByVal root As String) As String
    Dim p As String: p = root & "\inloc.txt"
    Dim f As Integer
    f = FreeFile: Open p For Output As #f
    Print #f, "1234567890";
    Close #f

    f = FreeFile: Open p For Input As #f
    Dim a As String: a = Input$(4, #f)
    Dim sk1 As Long: sk1 = Seek(f)
    Dim e1 As Boolean: e1 = EOF(f)
    Dim b As String: b = Input$(6, #f)
    Dim e2 As Boolean: e2 = EOF(f)
    Dim ePast As Long
    On Error Resume Next
    Err.Clear
    Dim c As String: c = Input$(1, #f)
    ePast = Err.Number
    On Error GoTo 0
    Close #f
    InputModePastEofErrorAndLocLof = a & "|" & sk1 & "|" & CStr(e1) & "|" & b & "|" & CStr(e2) & "|e=" & ePast
End Function

Public Function RandomModePutSparseRecordGapAndLof(ByVal root As String) As String
    Dim p As String: p = root & "\sparse.dat"
    Dim w As ShortCheckRec, r1 As ShortCheckRec, r3 As ShortCheckRec
    w.x = 123: w.y = 4567
    Dim f As Integer
    f = FreeFile: Open p For Random As #f Len = 16
    Put #f, 3, w
    Dim sz As Long: sz = LOF(f)
    Dim skAfterPut As Long: skAfterPut = Seek(f)
    Dim locAfterPut As Long: locAfterPut = Loc(f)
    Get #f, 1, r1
    Get #f, 3, r3
    Dim skAfterGet As Long: skAfterGet = Seek(f)
    Close #f
    RandomModePutSparseRecordGapAndLof = sz & "|" & skAfterPut & "," & locAfterPut & "|r1=" & r1.x & ":" & r1.y & "|r3=" & r3.x & ":" & r3.y & "|sk=" & skAfterGet
End Function

Public Function BinaryPutAtOffsetPastEofZeroFills(ByVal root As String) As String
    Dim p As String: p = root & "\gap.bin"
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Dim b As Byte: b = &H2A
    Put #f, 6, b
    Dim sz As Long: sz = LOF(f)
    Dim sk As Long: sk = Seek(f)
    Dim lc As Long: lc = Loc(f)
    Close #f
    BinaryPutAtOffsetPastEofZeroFills = sz & "|" & sk & "," & lc & "|" & ReadAllHex(p)
End Function

Public Function WriteAndInputBooleansDatesAndTyped(ByVal root As String) As String
    Dim p As String: p = root & "\typed.csv"
    Dim f As Integer
    f = FreeFile: Open p For Output As #f
    Write #f, True, False, DateSerial(2024, 2, 29), TimeSerial(13, 45, 59), -12.5, "a, ""b"""
    Close #f

    Dim b1 As Boolean, b2 As Boolean, d1 As Date, t1 As Date, num As Double, txt As String
    f = FreeFile: Open p For Input As #f
    Input #f, b1, b2, d1, t1, num, txt
    Close #f
    WriteAndInputBooleansDatesAndTyped = CStr(b1) & "," & CStr(b2) & "|" & Year(d1) & "-" & Month(d1) & "-" & Day(d1) & "|" & Hour(t1) & ":" & Minute(t1) & ":" & Second(t1) & "|" & CStr(num) & "|" & txt
End Function

Public Function OutputTruncatesAndCrossDirRenameRmDir(ByVal root As String) As String
    Dim da As String: da = root & "\a"
    Dim db As String: db = root & "\b"
    MkDir da: MkDir db
    Dim p1 As String: p1 = da & "\x.txt"
    Dim p2 As String: p2 = db & "\y.txt"
    Dim f As Integer
    f = FreeFile: Open p1 For Output As #f
    Print #f, "0123456789ABCDEF";
    Close #f
    Dim l1 As Long: l1 = FileLen(p1)
    f = FreeFile: Open p1 For Output As #f
    Print #f, "hi";
    Close #f
    Dim l2 As Long: l2 = FileLen(p1)
    Name p1 As p2
    Dim found As String: found = Dir(db & "\*.txt")
    Dim eRm As Long
    On Error Resume Next
    Err.Clear: RmDir db: eRm = Err.Number
    On Error GoTo 0
    Kill p2
    Dim afterKill As String: afterKill = Dir(db & "\*.txt")
    RmDir db
    RmDir da
    OutputTruncatesAndCrossDirRenameRmDir = l1 & "->" & l2 & "|dir=" & found & "|erm=" & eRm & "|after=[" & afterKill & "]"
End Function

Public Function PrintEmptyLineCommasAndTabWrap(ByVal root As String) As String
    Dim p As String: p = root & "\tabwrap.txt"
    Dim f As Integer
    f = FreeFile: Open p For Output As #f
    Print #f,
    Print #f, "", "A"
    Print #f, "123456"; Tab(3); "Z"
    Print #f, "P"; Spc(0); "Q"
    Close #f
    PrintEmptyLineCommasAndTabWrap = ReadAllHex(p)
End Function

Public Function RandomModeStringOverwriteNoBleed(ByVal root As String) As String
    Dim p As String: p = root & "\rstr.dat"
    Dim f As Integer
    f = FreeFile: Open p For Random As #f Len = 20
    Dim s1 As String: s1 = "ABCDEFGHIJ"
    Dim s2 As String: s2 = "XY"
    Put #f, 1, s1
    Put #f, 2, s1
    Put #f, 2, s2
    Dim r1 As String, r2 As String
    Get #f, 1, r1
    Seek #f, 2
    Get #f, , r2
    Dim sk As Long: sk = Seek(f)
    Close #f
    RandomModeStringOverwriteNoBleed = Len(r1) & ":" & r1 & "|" & Len(r2) & ":" & r2 & "|sk=" & sk
End Function

Public Function BinaryPutGet2DFixedIntColumnMajor(ByVal root As String) As String
    Dim p As String: p = root & "\m2d.bin"
    Dim w(1 To 2, 1 To 3) As Integer
    w(1, 1) = 1: w(1, 2) = 2: w(1, 3) = 3
    w(2, 1) = 4: w(2, 2) = 5: w(2, 3) = 6
    Dim f As Integer
    f = FreeFile: Open p For Binary As #f
    Put #f, 1, w
    Dim sz As Long: sz = LOF(f)
    Close #f
    Dim r(1 To 2, 1 To 3) As Integer
    f = FreeFile: Open p For Binary Access Read As #f
    Get #f, 1, r
    Close #f
    BinaryPutGet2DFixedIntColumnMajor = sz & "|" & ReadAllHex(p) & "|" & r(1, 1) & "," & r(2, 1) & "," & r(1, 2) & "," & r(2, 2) & "," & r(1, 3) & "," & r(2, 3)
End Function

Public Function LineInputMixedCrLfAndSeekPos(ByVal root As String) As String
    Dim p As String: p = root & "\eol.txt"
    WriteRawBytes p, "aa" & Chr$(13) & "bb" & Chr$(13) & Chr$(10) & "cc" & Chr$(10) & "dd"
    Dim f As Integer
    f = FreeFile: Open p For Input As #f
    Dim out As String: out = ""
    Dim cnt As Long: cnt = 0
    Do While Not EOF(f)
        Dim ln As String
        Line Input #f, ln
        cnt = cnt + 1
        out = out & "[" & Replace(ln, Chr$(10), "<LF>") & "@" & Seek(f) & "]"
    Loop
    Close #f
    LineInputMixedCrLfAndSeekPos = cnt & "|" & out
End Function

Public Function DirQuestionMarkAndCombinedAttrs(ByVal root As String) As String
    WriteRawBytes root & "\f1.txt", "1"
    WriteRawBytes root & "\f2.txt", "2"
    WriteRawBytes root & "\f10.txt", "10"
    SetAttr root & "\f1.txt", vbReadOnly + vbHidden
    Dim a1 As Long: a1 = GetAttr(root & "\f1.txt") And (vbReadOnly + vbHidden)
    SetAttr root & "\f1.txt", vbNormal
    Dim a2 As Long: a2 = GetAttr(root & "\f1.txt") And (vbReadOnly + vbHidden)
    Dim hits As String: hits = ""
    Dim cnt As Long: cnt = 0
    Dim d As String: d = Dir(root & "\f?.txt")
    Do While Len(d) > 0
        cnt = cnt + 1
        If Len(hits) > 0 Then hits = hits & ","
        hits = hits & d
        d = Dir()
    Loop
    DirQuestionMarkAndCombinedAttrs = a1 & "->" & a2 & "|" & cnt & ":" & hits
End Function

Public Function RandomModeSeekRewindAndFixedStringPad(ByVal root As String) As String
    Dim p As String: p = root & "\rfixed.dat"
    Dim f As Integer: f = FreeFile
    Open p For Random As #f Len = 12
    Dim fs1 As String * 10: fs1 = "Hi"
    Dim fs2 As String * 10: fs2 = "World"
    Put #f, 1, fs1
    Put #f, 2, fs2
    Dim sAfter As Long: sAfter = Seek(f)
    Dim lAfter As Long: lAfter = Loc(f)
    Seek #f, 1
    Dim got1 As String * 10, got2 As String * 10
    Get #f, , got1
    Dim sMid As Long: sMid = Seek(f)
    Dim lMid As Long: lMid = Loc(f)
    Get #f, , got2
    Dim sz As Long: sz = LOF(f)
    Close #f
    RandomModeSeekRewindAndFixedStringPad = sz & "|" & sAfter & "," & lAfter & "|" & sMid & "," & lMid & "|[" & got1 & "]|[" & got2 & "]"
End Function

Public Function BinaryPutGetCurrencyAndDateExactBytes(ByVal root As String) As String
    Dim p As String: p = root & "\curdt.bin"
    Dim f As Integer: f = FreeFile
    Dim c As Currency: c = CCur("123.4567")
    Dim dt As Date: dt = DateSerial(2024, 3, 15) + TimeSerial(12, 0, 0)
    Open p For Binary As #f
    Put #f, 1, c
    Put #f, , dt
    Dim sz As Long: sz = LOF(f)
    Close #f
    Dim c2 As Currency, dt2 As Date
    f = FreeFile
    Open p For Binary Access Read As #f
    Get #f, 1, c2
    Get #f, , dt2
    Close #f
    BinaryPutGetCurrencyAndDateExactBytes = sz & "|" & ReadAllHex(p) & "|" & CStr(c2) & "|" & Format$(dt2, "yyyy-mm-dd hh:nn:ss")
End Function

Public Function InputCsvBlankLinesAndUnquotedStrings(ByVal root As String) As String
    Dim p As String: p = root & "\blank_csv.txt"
    WriteRawBytes p, "  hello , +42 , -3.5" & Chr$(13) & Chr$(10) & Chr$(13) & Chr$(10) & "  ""quoted,text"" , 99 " & Chr$(13) & Chr$(10)
    Dim f As Integer: f = FreeFile
    Open p For Input As #f
    Dim s1 As String, n1 As Long, d1 As Double, s2 As String, n2 As Long, rest As String
    Input #f, s1, n1, d1
    Dim sk1 As Long: sk1 = Seek(f)
    Input #f, s2, n2
    Dim sk2 As Long: sk2 = Seek(f)
    Line Input #f, rest
    Dim atEof As Boolean: atEof = EOF(f)
    Close #f
    InputCsvBlankLinesAndUnquotedStrings = "[" & s1 & "]|" & n1 & "|" & d1 & "|sk1=" & sk1 & "|[" & s2 & "]|" & n2 & "|sk2=" & sk2 & "|rest=[" & rest & "]|eof=" & CStr(atEof)
End Function

Public Function BinaryPutGetDynamicByteArrayPreservesBounds(ByVal root As String) As String
    Dim p As String: p = root & "\dynbytes.bin"
    Dim a() As Byte
    ReDim a(2 To 5)
    a(2) = &H10: a(3) = &H20: a(4) = &H30: a(5) = &H40
    Dim f As Integer: f = FreeFile
    Open p For Binary As #f
    Put #f, 1, a
    Dim sz As Long: sz = LOF(f)
    Close #f
    Dim b(10 To 13) As Byte
    f = FreeFile
    Open p For Binary Access Read As #f
    Get #f, 1, b
    Close #f
    BinaryPutGetDynamicByteArrayPreservesBounds = sz & "|" & ReadAllHex(p) & "|" & LBound(b) & ".." & UBound(b) & ":" & b(10) & "," & b(11) & "," & b(12) & "," & b(13)
End Function

Public Function OpenMultipleModesSimultaneousAndSelectiveClose(ByVal root As String) As String
    WriteRawBytes root & "\in.txt", "seed"
    Dim f1 As Integer, f2 As Integer, f3 As Integer, f4 As Integer, f5 As Integer
    f1 = FreeFile: Open root & "\out.txt" For Output As #f1
    f2 = FreeFile: Open root & "\app.txt" For Append As #f2
    f3 = FreeFile: Open root & "\rnd.dat" For Random As #f3 Len = 8
    f4 = FreeFile: Open root & "\bin.dat" For Binary As #f4
    f5 = FreeFile: Open root & "\in.txt" For Input As #f5
    Dim attrs As String
    attrs = FileAttr(f1, 1) & "," & FileAttr(f2, 1) & "," & FileAttr(f3, 1) & "," & FileAttr(f4, 1) & "," & FileAttr(f5, 1)
    Close #f2, #f4
    Dim reused As Integer: reused = FreeFile
    Reset
    Dim afterReset As Integer: afterReset = FreeFile
    OpenMultipleModesSimultaneousAndSelectiveClose = attrs & "|reused=" & reused & "|f2=" & f2 & "|reset=" & afterReset
End Function

Public Function BinaryPutGetZeroLengthStringAndEmptyVariant(ByVal root As String) As String
    Dim p As String: p = root & "\zstr.bin"
    Dim f As Integer: f = FreeFile
    Open p For Binary As #f
    Dim emptyStr As String: emptyStr = ""
    Dim vEmpty As Variant
    Dim vEmptyStr As Variant: vEmptyStr = ""
    Put #f, 1, emptyStr
    Dim s1 As Long: s1 = Seek(f)
    Put #f, , vEmpty
    Dim s2 As Long: s2 = Seek(f)
    Put #f, , vEmptyStr
    Dim sz As Long: sz = LOF(f)
    Close #f

    Dim gEmpty As Variant, gEmptyStr As Variant
    Dim gStr As String: gStr = ""
    f = FreeFile
    Open p For Binary Access Read As #f
    Get #f, 1, gStr
    Dim gs1 As Long: gs1 = Seek(f)
    Get #f, , gEmpty
    Get #f, , gEmptyStr
    Close #f
    BinaryPutGetZeroLengthStringAndEmptyVariant = s1 & "," & s2 & "," & sz & "|" & ReadAllHex(p) & "|gs1=" & gs1 & "|vt=" & VarType(gEmpty) & "," & VarType(gEmptyStr) & ":" & Len(gEmptyStr)
End Function

Public Function PrintMultipleCommasAndSemicolonNumbers(ByVal root As String) As String
    Dim p As String: p = root & "\pnum.txt"
    Dim f As Integer: f = FreeFile
    Open p For Output As #f
    Print #f, 1; 2; -3; 4.5
    Print #f, "A"; 5; "B"
    Print #f, 1, 2
    Close #f
    PrintMultipleCommasAndSemicolonNumbers = ReadAllHex(p)
End Function

Public Function BinaryPutGetVariantExactHexBytes(ByVal root As String) As String
    Dim p As String: p = root & "\vhex.bin"
    Dim f As Integer: f = FreeFile
    Dim vb1 As Variant: vb1 = CByte(17)
    Dim vi1 As Variant: vi1 = CInt(-5)
    Dim vl1 As Variant: vl1 = CLng(100000)
    Dim vs1 As Variant: vs1 = CSng(1.5)
    Dim vd1 As Variant: vd1 = CDbl(2.5)
    Dim vc1 As Variant: vc1 = CCur("1.25")
    Dim vdt1 As Variant: vdt1 = DateSerial(2024, 1, 2)
    Dim vbo1 As Variant: vbo1 = True
    Open p For Binary As #f
    Put #f, 1, vb1: Put #f, , vi1: Put #f, , vl1: Put #f, , vs1
    Put #f, , vd1: Put #f, , vc1: Put #f, , vdt1: Put #f, , vbo1
    Dim sz As Long: sz = LOF(f)
    Close #f
    BinaryPutGetVariantExactHexBytes = sz & "|" & ReadAllHex(p)
End Function

Public Function RandomModeUdtVariableStringOverwrite(ByVal root As String) As String
    Dim p As String: p = root & "\rudt.dat"
    Dim f As Integer: f = FreeFile
    Dim w1 As PackedRec, w2 As PackedRec, w3 As PackedRec
    w1.b = 1: w1.i = 10: w1.l = 100: w1.fl = True: w1.c = CCur("1.5"): w1.dt = DateSerial(2024, 1, 1): w1.fs = "AA": w1.vs = "LONGSTRING"
    w2.b = 2: w2.i = 20: w2.l = 200: w2.fl = False: w2.c = CCur("2.5"): w2.dt = DateSerial(2024, 1, 2): w2.fs = "BB": w2.vs = "SECOND_LONG"
    w3.b = 3: w3.i = 30: w3.l = 300: w3.fl = True: w3.c = CCur("3.5"): w3.dt = DateSerial(2024, 1, 3): w3.fs = "CC": w3.vs = "THIRD"
    Open p For Random As #f Len = 64
    Put #f, 1, w1
    Put #f, 2, w2
    Put #f, 3, w3
    w2.vs = "S2"
    Put #f, 2, w2
    Dim sz As Long: sz = LOF(f)
    Dim r1 As PackedRec, r2 As PackedRec, r3 As PackedRec
    Get #f, 1, r1
    Get #f, 2, r2
    Get #f, 3, r3
    Close #f
    RandomModeUdtVariableStringOverwrite = sz & "|" & r1.l & ":" & r1.vs & "|" & r2.l & ":" & r2.vs & "|" & r3.l & ":" & r3.vs
End Function

Public Function KillWildcardAndRmDirNonEmptyError(ByVal root As String) As String
    Dim subf As String: subf = root & "\sub"
    MkDir subf
    WriteRawBytes subf & "\a1.tmp", "1"
    WriteRawBytes subf & "\a2.tmp", "2"
    WriteRawBytes subf & "\keep.txt", "k"
    Kill subf & "\a*.tmp"
    Dim rem1 As String: rem1 = Dir(subf & "\*")
    Dim eRm As Long, eMiss As Long
    On Error Resume Next
    RmDir subf
    eRm = Err.Number: Err.Clear
    Kill subf & "\nomatch*.tmp"
    eMiss = Err.Number: Err.Clear
    On Error GoTo 0
    Kill subf & "\keep.txt"
    RmDir subf
    Dim afterDir As String: afterDir = Dir(subf, vbDirectory)
    KillWildcardAndRmDirNonEmptyError = "rem=" & rem1 & "|erm=" & eRm & "|emiss=" & eMiss & "|after=[" & afterDir & "]"
End Function

Public Function InputCharsAndInputCp1252Strings(ByVal root As String) As String
    Dim p As String
    p = root & "\cp1252.txt"
    Dim f As Integer: f = FreeFile
    Open p For Output As #f
    Write #f, "caf" & Chr$(233), Chr$(128) & "100", "na" & Chr$(239) & "ve"
    Close #f
    Dim sz As Long: sz = FileLen(p)
    Dim s1 As String, s2 As String, s3 As String
    f = FreeFile
    Open p For Input As #f
    Input #f, s1, s2, s3
    Dim e1 As Boolean: e1 = EOF(f)
    Close #f
    f = FreeFile
    Open p For Input As #f
    Dim raw As String: raw = Input$(sz, #f)
    Dim e2 As Boolean: e2 = EOF(f)
    Close #f
    InputCharsAndInputCp1252Strings = sz & "|" & Asc(Mid$(s1, 4, 1)) & "," & Asc(Left$(s2, 1)) & "," & Asc(Mid$(s3, 3, 1)) & "|eof=" & CStr(e1) & "," & CStr(e2) & "|len=" & Len(raw)
End Function

Public Function RandomModeBadRecordAndLenErrors(ByVal root As String) As String
    Dim p As String: p = root & "\rec.dat"
    Dim f As Integer: f = FreeFile
    Dim eZeroLen As Long, eNegLen As Long, eGetZero As Long, ePutNeg As Long, eSeekZero As Long
    On Error Resume Next
    Open p For Random As #f Len = 0
    eZeroLen = Err.Number: Err.Clear
    Open p For Random As #f Len = -5
    eNegLen = Err.Number: Err.Clear
    Open p For Random As #f Len = 16
    Dim x As Long
    Get #f, 0, x
    eGetZero = Err.Number: Err.Clear
    Put #f, -1, x
    ePutNeg = Err.Number: Err.Clear
    Seek #f, 0
    eSeekZero = Err.Number: Err.Clear
    Close #f
    On Error GoTo 0
    RandomModeBadRecordAndLenErrors = "zl=" & eZeroLen & ",nl=" & eNegLen & ",gz=" & eGetZero & ",pn=" & ePutNeg & ",sz=" & eSeekZero
End Function

Public Function PrintWriteNumericSubtypesRawBytes(ByVal root As String) As String
    Dim p1 As String: p1 = root & "\pr.txt"
    Dim p2 As String: p2 = root & "\wr.txt"
    Dim f As Integer: f = FreeFile
    Open p1 For Output As #f
    Print #f, CCur("12.34"); CDec("56.78"); 90^; CSng(1.5); True; False; Empty; Null
    Close #f
    f = FreeFile
    Open p2 For Output As #f
    Write #f, CCur("12.34"), CDec("56.78"), 90^, CSng(1.5), True, False, Empty, Null
    Close #f
    PrintWriteNumericSubtypesRawBytes = ReadAllHex(p1) & "|" & ReadAllHex(p2)
End Function

Public Function DirHiddenReadOnlyAndExhaustionError(ByVal root As String) As String
    Dim p1 As String: p1 = root & "\vis.txt"
    Dim p2 As String: p2 = root & "\hid.txt"
    WriteRawBytes p1, "v"
    WriteRawBytes p2, "h"
    SetAttr p2, vbHidden
    Dim d1 As String, d2 As String
    d1 = Dir(root & "\*.txt")
    d2 = Dir()
    Dim eExtra As Long
    On Error Resume Next
    Dim d3 As String: d3 = Dir()
    eExtra = Err.Number: Err.Clear
    On Error GoTo 0
    Dim cntAll As Long: cntAll = 0
    Dim cur As String: cur = Dir(root & "\*.txt", vbHidden)
    Do While Len(cur) > 0
        cntAll = cntAll + 1
        cur = Dir()
    Loop
    SetAttr p2, vbNormal
    DirHiddenReadOnlyAndExhaustionError = d1 & "|next=[" & d2 & "]|extra=" & eExtra & "|withHid=" & cntAll
End Function

Public Function NameExistingOpenAndFileCopyMissingErrors(ByVal root As String) As String
    Dim p1 As String: p1 = root & "\a.txt"
    Dim p2 As String: p2 = root & "\b.txt"
    Dim subD As String: subD = root & "\sub"
    MkDir subD
    WriteRawBytes p1, "one"
    WriteRawBytes p2, "two"
    Dim eExists As Long, eOpen As Long, eMissing As Long
    On Error Resume Next
    Name p1 As p2
    eExists = Err.Number: Err.Clear
    Dim f As Integer: f = FreeFile
    Open p1 For Input As #f
    Name p1 As root & "\c.txt"
    eOpen = Err.Number: Err.Clear
    Close #f
    FileCopy root & "\nope.txt", root & "\out.txt"
    eMissing = Err.Number: Err.Clear
    On Error GoTo 0
    Name p1 As subD & "\moved.txt"
    Dim movedLen As Long: movedLen = FileLen(subD & "\moved.txt")
    NameExistingOpenAndFileCopyMissingErrors = "ex=" & eExists & ",op=" & eOpen & ",ms=" & eMissing & "|moved=" & movedLen & "|old=[" & Dir(p1) & "]"
End Function

Public Function FileLenAndGetAttrOnMissingAndDir(ByVal root As String) As String
    Dim p As String: p = root & "\f.txt"
    Dim pEmpty As String: pEmpty = root & "\empty.txt"
    Dim subD As String: subD = root & "\subd"
    MkDir subD
    WriteRawBytes p, "hello"
    WriteRawBytes pEmpty, ""
    Dim l1 As Long: l1 = FileLen(p)
    Dim l0 As Long: l0 = FileLen(pEmpty)
    Dim aFile As Long: aFile = GetAttr(p) And vbDirectory
    Dim aDir As Long: aDir = GetAttr(subD) And vbDirectory
    Dim eMissLen As Long, eMissAttr As Long, lDir As Long, eDirLen As Long, tmp As Long
    On Error Resume Next
    Err.Clear: lDir = FileLen(subD): eDirLen = Err.Number
    Err.Clear: tmp = FileLen(root & "\missing.txt"): eMissLen = Err.Number
    Err.Clear: tmp = GetAttr(root & "\missing.txt"): eMissAttr = Err.Number
    On Error GoTo 0
    FileLenAndGetAttrOnMissingAndDir = l1 & "," & l0 & "|af=" & aFile & ",ad=" & aDir & "|dir=" & lDir & ":" & eDirLen & "|e=" & eMissLen & "," & eMissAttr
End Function

Public Function BinarySeekPastEofAndReadZeroEof(ByVal root As String) As String
    Dim p As String: p = root & "\bseek.bin"
    WriteRawBytes p, "ABCD"
    Dim f As Integer: f = FreeFile
    Open p For Binary Access Read As #f
    Seek #f, 100
    Dim sk0 As Long: sk0 = Seek(f)
    Dim e0 As Boolean: e0 = EOF(f)
    Dim b As Byte: b = 99
    Get #f, , b
    Dim e1 As Boolean: e1 = EOF(f)
    Dim sk1 As Long: sk1 = Seek(f)
    Seek #f, 1
    Dim e2 As Boolean: e2 = EOF(f)
    Dim b1 As Byte
    Get #f, , b1
    Close #f
    BinarySeekPastEofAndReadZeroEof = sk0 & ":" & CStr(e0) & "|b=" & b & ":" & CStr(e1) & ":" & sk1 & "|rw=" & CStr(e2) & ":" & b1
End Function

Public Function OutputModeSeekRewindAndOverwrite(ByVal root As String) As String
    Dim p As String: p = root & "\ow.txt"
    Dim f As Integer: f = FreeFile
    Open p For Output As #f
    Print #f, "ABCDEF";
    Seek #f, 3
    Dim sk1 As Long: sk1 = Seek(f)
    Print #f, "xy";
    Dim sk2 As Long: sk2 = Seek(f)
    Dim sz As Long: sz = LOF(f)
    Close #f
    OutputModeSeekRewindAndOverwrite = sk1 & "," & sk2 & "," & sz & "|" & ReadAllHex(p)
End Function

Public Function InputNumberOverflowAndFixedStringTrunc(ByVal root As String) As String
    Dim p As String: p = root & "\ovf.csv"
    Dim f As Integer: f = FreeFile
    Open p For Output As #f
    Write #f, 99999, "hello", DateSerial(2024, 6, 15)
    Close #f
    Dim i As Integer, fs As String * 3, dt As Date
    Dim eOvf As Long, eNext As Long
    f = FreeFile
    Open p For Input As #f
    On Error Resume Next
    Err.Clear: Input #f, i: eOvf = Err.Number
    Err.Clear: Input #f, fs, dt: eNext = Err.Number
    On Error GoTo 0
    Close #f
    InputNumberOverflowAndFixedStringTrunc = "e=" & eOvf & "," & eNext & ",i=" & i & "|fs=[" & fs & "]|dt=" & Year(dt) & "-" & Month(dt) & "-" & Day(dt)
End Function

Public Function BinaryPutGetFixedArraysDirect(ByVal root As String) As String
    Dim p As String: p = root & "\fixarr.bin"
    Dim b(1 To 2, 1 To 2) As Long
    b(1, 1) = 11: b(2, 1) = 21: b(1, 2) = 12: b(2, 2) = 22
    Dim c(1 To 3) As Integer
    c(1) = -5: c(2) = 0: c(3) = 32767
    Dim d(0 To 1) As Single
    d(0) = 1.5: d(1) = -2.25
    Dim f As Integer: f = FreeFile
    Open p For Binary As #f
    Put #f, 1, b
    Put #f, , c
    Put #f, , d
    Dim sz As Long: sz = LOF(f)
    Close #f

    Dim rb(1 To 2, 1 To 2) As Long
    Dim rc(1 To 3) As Integer
    Dim rd(0 To 1) As Single
    f = FreeFile
    Open p For Binary Access Read As #f
    Get #f, 1, rb
    Get #f, , rc
    Get #f, , rd
    Close #f
    BinaryPutGetFixedArraysDirect = "sz=" & sz & "|" & ReadAllHex(p) & "|" & rb(1, 1) & "," & rb(2, 1) & "," & rb(1, 2) & "," & rb(2, 2) & "|" & rc(1) & "," & rc(2) & "," & rc(3) & "|" & rd(0) & "," & rd(1)
End Function

Public Function RandomModeSequentialLoopAndEof(ByVal root As String) As String
    Dim p As String: p = root & "\seq.dat"
    Dim w As ShortCheckRec
    Dim f As Integer: f = FreeFile
    Open p For Random As #f Len = 12
    w.x = 10: w.y = 100: Put #f, 1, w
    w.x = 20: w.y = 200: Put #f, 2, w
    w.x = 30: w.y = 300: Put #f, 3, w
    Close #f

    Dim r As ShortCheckRec
    Dim n As Long: n = 0
    Dim log As String: log = ""
    f = FreeFile
    Open p For Random As #f Len = 12
    Do While Not EOF(f)
        r.x = -1: r.y = -1
        Get #f, , r
        n = n + 1
        If n > 1 Then log = log & ","
        log = log & r.x & ":" & r.y & ":" & CStr(EOF(f))
        If n >= 6 Then Exit Do
    Loop
    Close #f
    RandomModeSequentialLoopAndEof = n & "|" & log
End Function

Public Function PrintTabWrapAndSpcEdges(ByVal root As String) As String
    Dim p As String: p = root & "\tabspc.txt"
    Dim f As Integer: f = FreeFile
    Dim eSpc As Long, eTab As Long
    Open p For Output As #f
    Print #f, "12345"; Tab(3); "X"
    Print #f, "A"; Spc(0); "B"
    Print #f, Tab(0); "Z"
    On Error Resume Next
    Err.Clear: Print #f, "A"; Spc(-5); "C": eSpc = Err.Number
    Err.Clear: Print #f, Tab(-2); "W": eTab = Err.Number
    On Error GoTo 0
    Close #f
    PrintTabWrapAndSpcEdges = "e=" & eSpc & "," & eTab & "|" & ReadAllHex(p)
End Function

Public Function WriteAndInputSpecialLiteralsRawHex(ByVal root As String) As String
    Dim p As String: p = root & "\spec.csv"
    Dim f As Integer: f = FreeFile
    Open p For Output As #f
    Write #f, Null, Empty, True, False, CVErr(13), DateSerial(2024, 1, 2), ""
    Close #f
    Dim v1 As Variant, v2 As Variant, v3 As Variant, v4 As Variant, v5 As Variant, v6 As Variant, v7 As Variant
    f = FreeFile
    Open p For Input As #f
    Input #f, v1, v2, v3, v4, v5, v6, v7
    Close #f
    WriteAndInputSpecialLiteralsRawHex = ReadAllHex(p) & "|vt=" & VarType(v1) & "," & VarType(v2) & "," & VarType(v3) & "," & VarType(v4) & "," & VarType(v5) & "," & VarType(v6) & "," & VarType(v7) & "|vals=" & CStr(v3) & "," & CStr(v4) & "," & Year(v6) & "-" & Month(v6) & "-" & Day(v6) & ",[" & v7 & "]"
End Function

Public Function FreeFileReuseAndBadFileNumErrors(ByVal root As String) As String
    Dim p1 As String: p1 = root & "\f1.txt"
    Dim p2 As String: p2 = root & "\f2.txt"
    Dim p3 As String: p3 = root & "\f3.txt"
    Dim p4 As String: p4 = root & "\f4.txt"
    WriteRawBytes p1, "1": WriteRawBytes p2, "2": WriteRawBytes p3, "3": WriteRawBytes p4, "4"
    Dim a As Integer: a = FreeFile(0): Open p1 For Input As #a
    Dim b As Integer: b = FreeFile(0): Open p2 For Input As #b
    Dim c As Integer: c = FreeFile(0): Open p3 For Input As #c
    Dim hi1 As Integer: hi1 = FreeFile(1): Open p4 For Binary Access Read As #hi1
    Dim hi2 As Integer: hi2 = FreeFile(1)
    Close #b
    Dim reused As Integer: reused = FreeFile(0)
    Close #a, #c, #hi1
    Dim e0 As Long, eNeg As Long, e511 As Long, e512 As Long, e513 As Long
    On Error Resume Next
    Err.Clear: Open p1 For Input As #0: e0 = Err.Number
    Err.Clear: Open p1 For Input As #-1: eNeg = Err.Number
    Err.Clear: Open p1 For Input As #511: e511 = Err.Number: Close #511
    Err.Clear: Open p1 For Input As #512: e512 = Err.Number: Close #512
    Err.Clear: Open p1 For Input As #513: e513 = Err.Number: Close #513
    On Error GoTo 0
    FreeFileReuseAndBadFileNumErrors = a & "," & b & "," & c & "|hi=" & hi1 & "," & hi2 & "|reuse=" & reused & "|e=" & e0 & "," & eNeg & "," & e511 & "," & e512 & "," & e513
End Function

Public Function MkDirRmDirChDirKillErrorCodes(ByVal root As String) As String
    Dim d As String: d = root & "\dir1"
    MkDir d
    Dim eMk As Long, eRm As Long, eCh As Long, eKill As Long
    On Error Resume Next
    Err.Clear: MkDir d: eMk = Err.Number
    Err.Clear: RmDir root & "\nope": eRm = Err.Number
    Err.Clear: ChDir root & "\nope": eCh = Err.Number
    Err.Clear: Kill root & "\nope.txt": eKill = Err.Number
    On Error GoTo 0
    RmDir d
    MkDirRmDirChDirKillErrorCodes = eMk & "," & eRm & "," & eCh & "," & eKill
End Function

Public Function BinaryGetIntoDynamicByteArraySizing(ByVal root As String) As String
    Dim p As String: p = root & "\bsz.bin"
    WriteRawBytes p, "ABCD"
    Dim b() As Byte
    ReDim b(0 To 1)
    Dim f As Integer: f = FreeFile
    Open p For Binary Access Read As #f
    Get #f, 1, b
    Dim sk1 As Long: sk1 = Seek(f)
    Dim e1 As Boolean: e1 = EOF(f)
    Dim r1 As String: r1 = LBound(b) & ".." & UBound(b) & ":" & b(0) & "," & b(1)
    ReDim b(0 To 5)
    b(4) = 99: b(5) = 88
    Get #f, 1, b
    Dim sk2 As Long: sk2 = Seek(f)
    Dim e2 As Boolean: e2 = EOF(f)
    Close #f
    BinaryGetIntoDynamicByteArraySizing = r1 & "@" & sk1 & ":" & CStr(e1) & "|" & b(0) & "," & b(3) & "," & b(4) & "," & b(5) & "@" & sk2 & ":" & CStr(e2)
End Function

Public Function SeekZeroAndNegativeErrorsAcrossModes(ByVal root As String) As String
    Dim p As String: p = root & "\skerr.bin"
    WriteRawBytes p, "12345678"
    Dim f As Integer: f = FreeFile
    Dim eB0 As Long, eBn As Long, eI0 As Long, eR0 As Long
    Open p For Binary Access Read As #f
    On Error Resume Next
    Err.Clear: Seek #f, 0: eB0 = Err.Number
    Err.Clear: Seek #f, -3: eBn = Err.Number
    On Error GoTo 0
    Dim skB As Long: skB = Seek(f)
    Close #f

    f = FreeFile
    Open p For Input As #f
    On Error Resume Next
    Err.Clear: Seek #f, 0: eI0 = Err.Number
    On Error GoTo 0
    Close #f

    f = FreeFile
    Open p For Random As #f Len = 4
    On Error Resume Next
    Err.Clear: Seek #f, 0: eR0 = Err.Number
    On Error GoTo 0
    Close #f
    SeekZeroAndNegativeErrorsAcrossModes = eB0 & "," & eBn & "," & skB & "|" & eI0 & "|" & eR0
End Function

Public Function PrintAndWriteBareAndTrailingPunctHex(ByVal root As String) As String
    Dim p1 As String: p1 = root & "\p1.txt"
    Dim p2 As String: p2 = root & "\p2.txt"
    Dim f As Integer: f = FreeFile
    Open p1 For Output As #f
    Print #f, "A";
    Print #f, "B",
    Print #f, "C"
    Close #f

    f = FreeFile
    Open p2 For Output As #f
    Write #f,
    Write #f, "X"; "Y"
    Write #f, 1, 2
    Close #f
    PrintAndWriteBareAndTrailingPunctHex = ReadAllHex(p1) & "|" & ReadAllHex(p2)
End Function

Public Function InputCsvWhitespaceAndNoTrailingCrlf(ByVal root As String) As String
    Dim p As String: p = root & "\ws.csv"
    WriteRawBytes p, "  -42  ,  3.25 , #1899-12-30# , #TRUE# , ""end"""
    Dim n As Long, d As Double, dt As Date, b As Boolean, s As String
    Dim f As Integer: f = FreeFile
    Open p For Input As #f
    Input #f, n, d, dt, b, s
    Dim atEof As Boolean: atEof = EOF(f)
    Close #f
    InputCsvWhitespaceAndNoTrailingCrlf = n & "|" & CStr(d) & "|" & Year(dt) & "-" & Month(dt) & "-" & Day(dt) & "|" & CStr(b) & "|" & s & "|eof=" & CStr(atEof)
End Function

Public Function RandomModeFullUdtWithFixedArrayOverwrite(ByVal root As String) As String
    Dim p As String: p = root & "\fulludt.dat"
    Dim w As PackedRec, r1 As PackedRec, r2 As PackedRec
    w.b = 7: w.i = -12: w.l = 987654: w.fl = True: w.c = CCur(42.125): w.dt = DateSerial(2025, 3, 1): w.fs = "HELL": w.vs = "long-initial-text"
    Dim f As Integer: f = FreeFile
    Open p For Random As #f Len = 96
    Put #f, 1, w
    w.vs = "ok": w.i = 99
    Put #f, 2, w
    Put #f, 1, w
    Dim sz As Long: sz = LOF(f)
    Get #f, 1, r1
    Get #f, 2, r2
    Close #f
    RandomModeFullUdtWithFixedArrayOverwrite = sz & "|" & r1.b & "," & r1.i & "," & r1.l & "," & CStr(r1.fl) & "," & CStr(r1.c) & "," & Year(r1.dt) & "-" & Month(r1.dt) & "-" & Day(r1.dt) & ",[" & r1.fs & "]," & r1.vs & "|" & r2.i & "," & r2.vs
End Function

Public Function RunAll(ByVal baseRoot As String) As String
    Dim names(1 To 100) As String
    names(1) = "PrintSpacingAndZones"
    names(2) = "WriteFormatting"
    names(3) = "InputRoundTrip"
    names(4) = "InputUnquotedAndEof"
    names(5) = "LineInputEndings"
    names(6) = "InputCharsAndPositions"
    names(7) = "AppendMode"
    names(8) = "BinaryPutGetScalars"
    names(9) = "BinaryPutGetPackedUdt"
    names(10) = "RandomRecordsAndErrors"
    names(11) = "FreeFileAndMultiClose"
    names(12) = "AccessReadAndFileCopyGuards"
    names(13) = "DirsCurDirChDir"
    names(14) = "DirWildcardsAndAttrs"
    names(15) = "NameRenameAndKill"
    names(16) = "ErrorCodesMatrix"
    names(17) = "WriteInputCvErr"
    names(18) = "WriteInputEmpty"
    names(19) = "Cp1252PrintGetRoundTrip"
    names(20) = "All256BytesStringRoundTrip"
    names(21) = "UdtFixedStringArrayPutGet"
    names(22) = "RandomGetShortLenError"
    names(23) = "AccessWriteAndOutputErrors"
    names(24) = "BinaryPutGetVariantTypes"
    names(25) = "BinaryPutGetNestedUdt"
    names(26) = "SeekLocLofAcrossModes"
    names(27) = "InputCsvQuotesAndSpecials"
    names(28) = "FileCopyResetAndFreeFileRanges"
    names(29) = "BinaryPutGetByteArrayAndFixedString"
    names(30) = "BinaryPutGetSingleLongLongAndNull"
    names(31) = "InputLineRewindSeekAndEof"
    names(32) = "SetAttrAndFileDateTime"
    names(33) = "BinaryPutGetVariantModuleAndUdt"
    names(34) = "BinaryGetIndexSideEffectOnce"
    names(35) = "BinaryPutGetNestedUdtArrays"
    names(36) = "FileCopyLargeMultiChunk"
    names(37) = "BinaryGetFixedUdtArraysAndErase"
    names(38) = "BinaryGetGlobalFixedVariantArray"
    names(39) = "BinaryPutVariantExpressionsAndParenlessFn"
    names(40) = "RandomGetShortRecordPreservesSentinelAndSeek"
    names(41) = "BinaryUdtDynamicNestedUdtArray"
    names(42) = "BinaryVariantErrorAndDecimal"
    names(43) = "BinaryVariantNestedArrays"
    names(44) = "BinaryUdtDynamicStringAndVariantArray"
    names(45) = "RandomModeVariantErrorDecimalArray"
    names(46) = "BinaryUdt2DFixedAndDynamicArrays"
    names(47) = "BinaryStringGetShorterLongerAndEmpty"
    names(48) = "PrintTabSpcAndTrailingSemicolon"
    names(49) = "InputTypedVarsAndCoercions"
    names(50) = "FileAttrModeAndOpenErrors"
    names(51) = "BinaryPutGetNegativeAndSpecialFloats"
    names(52) = "RandomModeDefaultLenAndImplicitRecordAdvance"
    names(53) = "BinaryDynamicArrayEmptyAndNegativeBounds"
    names(54) = "PrintAndWriteSpecialTypesAndWidth"
    names(55) = "LineInputLongLineAndTrailingBlankLines"
    names(56) = "BinaryPutGet3DArrayAndVariantTypedArrays"
    names(57) = "BinaryPutOverwriteMiddlePreservesTail"
    names(58) = "AppendModeCreateSeekAndMultipleWrites"
    names(59) = "InputCharsCp1252AndPastEofError"
    names(60) = "LockUnlockAndBadModeErrors"
    names(61) = "InputModePastEofErrorAndLocLof"
    names(62) = "RandomModePutSparseRecordGapAndLof"
    names(63) = "BinaryPutAtOffsetPastEofZeroFills"
    names(64) = "WriteAndInputBooleansDatesAndTyped"
    names(65) = "OutputTruncatesAndCrossDirRenameRmDir"
    names(66) = "PrintEmptyLineCommasAndTabWrap"
    names(67) = "RandomModeStringOverwriteNoBleed"
    names(68) = "BinaryPutGet2DFixedIntColumnMajor"
    names(69) = "LineInputMixedCrLfAndSeekPos"
    names(70) = "DirQuestionMarkAndCombinedAttrs"
    names(71) = "RandomModeSeekRewindAndFixedStringPad"
    names(72) = "BinaryPutGetCurrencyAndDateExactBytes"
    names(73) = "InputCsvBlankLinesAndUnquotedStrings"
    names(74) = "BinaryPutGetDynamicByteArrayPreservesBounds"
    names(75) = "OpenMultipleModesSimultaneousAndSelectiveClose"
    names(76) = "BinaryPutGetZeroLengthStringAndEmptyVariant"
    names(77) = "PrintMultipleCommasAndSemicolonNumbers"
    names(78) = "BinaryPutGetVariantExactHexBytes"
    names(79) = "RandomModeUdtVariableStringOverwrite"
    names(80) = "KillWildcardAndRmDirNonEmptyError"
    names(81) = "InputCharsAndInputCp1252Strings"
    names(82) = "RandomModeBadRecordAndLenErrors"
    names(83) = "PrintWriteNumericSubtypesRawBytes"
    names(84) = "DirHiddenReadOnlyAndExhaustionError"
    names(85) = "NameExistingOpenAndFileCopyMissingErrors"
    names(86) = "FileLenAndGetAttrOnMissingAndDir"
    names(87) = "BinarySeekPastEofAndReadZeroEof"
    names(88) = "OutputModeSeekRewindAndOverwrite"
    names(89) = "InputNumberOverflowAndFixedStringTrunc"
    names(90) = "BinaryPutGetFixedArraysDirect"
    names(91) = "RandomModeSequentialLoopAndEof"
    names(92) = "PrintTabWrapAndSpcEdges"
    names(93) = "WriteAndInputSpecialLiteralsRawHex"
    names(94) = "FreeFileReuseAndBadFileNumErrors"
    names(95) = "MkDirRmDirChDirKillErrorCodes"
    names(96) = "BinaryGetIntoDynamicByteArraySizing"
    names(97) = "SeekZeroAndNegativeErrorsAcrossModes"
    names(98) = "PrintAndWriteBareAndTrailingPunctHex"
    names(99) = "InputCsvWhitespaceAndNoTrailingCrlf"
    names(100) = "RandomModeFullUdtWithFixedArrayOverwrite"

    Dim out As String
    out = ""
    Dim i As Long
    For i = 1 To 100
        Dim subDir As String
        subDir = baseRoot & "\s" & CStr(i)
        MkDir subDir
        Dim val As String
        Select Case i
            Case 1: val = PrintSpacingAndZones(subDir)
            Case 2: val = WriteFormatting(subDir)
            Case 3: val = InputRoundTrip(subDir)
            Case 4: val = InputUnquotedAndEof(subDir)
            Case 5: val = LineInputEndings(subDir)
            Case 6: val = InputCharsAndPositions(subDir)
            Case 7: val = AppendMode(subDir)
            Case 8: val = BinaryPutGetScalars(subDir)
            Case 9: val = BinaryPutGetPackedUdt(subDir)
            Case 10: val = RandomRecordsAndErrors(subDir)
            Case 11: val = FreeFileAndMultiClose(subDir)
            Case 12: val = AccessReadAndFileCopyGuards(subDir)
            Case 13: val = DirsCurDirChDir(subDir)
            Case 14: val = DirWildcardsAndAttrs(subDir)
            Case 15: val = NameRenameAndKill(subDir)
            Case 16: val = ErrorCodesMatrix(subDir)
            Case 17: val = WriteInputCvErr(subDir)
            Case 18: val = WriteInputEmpty(subDir)
            Case 19: val = Cp1252PrintGetRoundTrip(subDir)
            Case 20: val = All256BytesStringRoundTrip(subDir)
            Case 21: val = UdtFixedStringArrayPutGet(subDir)
            Case 22: val = RandomGetShortLenError(subDir)
            Case 23: val = AccessWriteAndOutputErrors(subDir)
            Case 24: val = BinaryPutGetVariantTypes(subDir)
            Case 25: val = BinaryPutGetNestedUdt(subDir)
            Case 26: val = SeekLocLofAcrossModes(subDir)
            Case 27: val = InputCsvQuotesAndSpecials(subDir)
            Case 28: val = FileCopyResetAndFreeFileRanges(subDir)
            Case 29: val = BinaryPutGetByteArrayAndFixedString(subDir)
            Case 30: val = BinaryPutGetSingleLongLongAndNull(subDir)
            Case 31: val = InputLineRewindSeekAndEof(subDir)
            Case 32: val = SetAttrAndFileDateTime(subDir)
            Case 33: val = BinaryPutGetVariantModuleAndUdt(subDir)
            Case 34: val = BinaryGetIndexSideEffectOnce(subDir)
            Case 35: val = BinaryPutGetNestedUdtArrays(subDir)
            Case 36: val = FileCopyLargeMultiChunk(subDir)
            Case 37: val = BinaryGetFixedUdtArraysAndErase(subDir)
            Case 38: val = BinaryGetGlobalFixedVariantArray(subDir)
            Case 39: val = BinaryPutVariantExpressionsAndParenlessFn(subDir)
            Case 40: val = RandomGetShortRecordPreservesSentinelAndSeek(subDir)
            Case 41: val = BinaryUdtDynamicNestedUdtArray(subDir)
            Case 42: val = BinaryVariantErrorAndDecimal(subDir)
            Case 43: val = BinaryVariantNestedArrays(subDir)
            Case 44: val = BinaryUdtDynamicStringAndVariantArray(subDir)
            Case 45: val = RandomModeVariantErrorDecimalArray(subDir)
            Case 46: val = BinaryUdt2DFixedAndDynamicArrays(subDir)
            Case 47: val = BinaryStringGetShorterLongerAndEmpty(subDir)
            Case 48: val = PrintTabSpcAndTrailingSemicolon(subDir)
            Case 49: val = InputTypedVarsAndCoercions(subDir)
            Case 50: val = FileAttrModeAndOpenErrors(subDir)
            Case 51: val = BinaryPutGetNegativeAndSpecialFloats(subDir)
            Case 52: val = RandomModeDefaultLenAndImplicitRecordAdvance(subDir)
            Case 53: val = BinaryDynamicArrayEmptyAndNegativeBounds(subDir)
            Case 54: val = PrintAndWriteSpecialTypesAndWidth(subDir)
            Case 55: val = LineInputLongLineAndTrailingBlankLines(subDir)
            Case 56: val = BinaryPutGet3DArrayAndVariantTypedArrays(subDir)
            Case 57: val = BinaryPutOverwriteMiddlePreservesTail(subDir)
            Case 58: val = AppendModeCreateSeekAndMultipleWrites(subDir)
            Case 59: val = InputCharsCp1252AndPastEofError(subDir)
            Case 60: val = LockUnlockAndBadModeErrors(subDir)
            Case 61: val = InputModePastEofErrorAndLocLof(subDir)
            Case 62: val = RandomModePutSparseRecordGapAndLof(subDir)
            Case 63: val = BinaryPutAtOffsetPastEofZeroFills(subDir)
            Case 64: val = WriteAndInputBooleansDatesAndTyped(subDir)
            Case 65: val = OutputTruncatesAndCrossDirRenameRmDir(subDir)
            Case 66: val = PrintEmptyLineCommasAndTabWrap(subDir)
            Case 67: val = RandomModeStringOverwriteNoBleed(subDir)
            Case 68: val = BinaryPutGet2DFixedIntColumnMajor(subDir)
            Case 69: val = LineInputMixedCrLfAndSeekPos(subDir)
            Case 70: val = DirQuestionMarkAndCombinedAttrs(subDir)
            Case 71: val = RandomModeSeekRewindAndFixedStringPad(subDir)
            Case 72: val = BinaryPutGetCurrencyAndDateExactBytes(subDir)
            Case 73: val = InputCsvBlankLinesAndUnquotedStrings(subDir)
            Case 74: val = BinaryPutGetDynamicByteArrayPreservesBounds(subDir)
            Case 75: val = OpenMultipleModesSimultaneousAndSelectiveClose(subDir)
            Case 76: val = BinaryPutGetZeroLengthStringAndEmptyVariant(subDir)
            Case 77: val = PrintMultipleCommasAndSemicolonNumbers(subDir)
            Case 78: val = BinaryPutGetVariantExactHexBytes(subDir)
            Case 79: val = RandomModeUdtVariableStringOverwrite(subDir)
            Case 80: val = KillWildcardAndRmDirNonEmptyError(subDir)
            Case 81: val = InputCharsAndInputCp1252Strings(subDir)
            Case 82: val = RandomModeBadRecordAndLenErrors(subDir)
            Case 83: val = PrintWriteNumericSubtypesRawBytes(subDir)
            Case 84: val = DirHiddenReadOnlyAndExhaustionError(subDir)
            Case 85: val = NameExistingOpenAndFileCopyMissingErrors(subDir)
            Case 86: val = FileLenAndGetAttrOnMissingAndDir(subDir)
            Case 87: val = BinarySeekPastEofAndReadZeroEof(subDir)
            Case 88: val = OutputModeSeekRewindAndOverwrite(subDir)
            Case 89: val = InputNumberOverflowAndFixedStringTrunc(subDir)
            Case 90: val = BinaryPutGetFixedArraysDirect(subDir)
            Case 91: val = RandomModeSequentialLoopAndEof(subDir)
            Case 92: val = PrintTabWrapAndSpcEdges(subDir)
            Case 93: val = WriteAndInputSpecialLiteralsRawHex(subDir)
            Case 94: val = FreeFileReuseAndBadFileNumErrors(subDir)
            Case 95: val = MkDirRmDirChDirKillErrorCodes(subDir)
            Case 96: val = BinaryGetIntoDynamicByteArraySizing(subDir)
            Case 97: val = SeekZeroAndNegativeErrorsAcrossModes(subDir)
            Case 98: val = PrintAndWriteBareAndTrailingPunctHex(subDir)
            Case 99: val = InputCsvWhitespaceAndNoTrailingCrlf(subDir)
            Case 100: val = RandomModeFullUdtWithFixedArrayOverwrite(subDir)
        End Select
        Reset
        out = out & names(i) & "=" & val & vbLf
    Next i
    RunAll = out
End Function
