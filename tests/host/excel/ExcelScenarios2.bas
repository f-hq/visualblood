Attribute VB_Name = "ExcelScenarios2"
Option Explicit

Private gLog2 As String

Private Sub Note2(ByVal msg As String)
    gLog2 = gLog2 & msg & ";"
End Sub

Private Function Finish2() As String
    Finish2 = gLog2
    gLog2 = ""
End Function

Public Function RangeAutoFillLinearSeriesAndFormula() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 15
    ActiveSheet.Range("A1:A2").AutoFill Destination:=ActiveSheet.Range("A1:A5")
    ActiveSheet.Range("B1").Formula = "=A1*2"
    ActiveSheet.Range("B1").AutoFill Destination:=ActiveSheet.Range("B1:B5")
    Note2 "s=" & CStr(ActiveSheet.Range("A3").Value) & "," & CStr(ActiveSheet.Range("A4").Value) & "," & CStr(ActiveSheet.Range("A5").Value)
    Note2 "f=" & ActiveSheet.Range("B5").Formula & "=" & CStr(ActiveSheet.Range("B5").Value)
    RangeAutoFillLinearSeriesAndFormula = Finish2()
End Function

Public Function RangeTextToColumnsDelimitedCommaAndPipe() As String
    ActiveSheet.Range("A1").Value = "alpha,10,true"
    ActiveSheet.Range("A2").Value = "beta,20,false"
    ActiveSheet.Range("A1:A2").TextToColumns Destination:=ActiveSheet.Range("C1"), DataType:=1, Comma:=True
    ActiveSheet.Range("A4").Value = "x|y|30"
    ActiveSheet.Range("A4").TextToColumns Destination:=ActiveSheet.Range("C4"), DataType:=1, Other:=True, OtherChar:="|"
    Note2 "c1=" & ActiveSheet.Range("C1").Value & ":" & CStr(ActiveSheet.Range("D1").Value) & ":" & CStr(ActiveSheet.Range("E1").Value)
    Note2 "c2=" & ActiveSheet.Range("C2").Value & ":" & CStr(ActiveSheet.Range("D2").Value) & ":" & CStr(ActiveSheet.Range("E2").Value)
    Note2 "p=" & ActiveSheet.Range("C4").Value & ":" & ActiveSheet.Range("D4").Value & ":" & CStr(ActiveSheet.Range("E4").Value)
    RangeTextToColumnsDelimitedCommaAndPipe = Finish2()
End Function

Public Function WorksheetListObjectsAddInspectHeadersAndDataBody() As String
    ActiveSheet.Range("A1").Value = "Item": ActiveSheet.Range("B1").Value = "Qty"
    ActiveSheet.Range("A2").Value = "Pen": ActiveSheet.Range("B2").Value = 3
    ActiveSheet.Range("A3").Value = "Book": ActiveSheet.Range("B3").Value = 7
    Dim lo As ListObject
    Set lo = ActiveSheet.ListObjects.Add(1, ActiveSheet.Range("A1:B3"), , 1)
    lo.Name = "SalesTbl"
    Note2 "cnt=" & CStr(ActiveSheet.ListObjects.Count) & ",nm=" & ActiveSheet.ListObjects("SalesTbl").Name
    Note2 "rng=" & lo.Range.Address(False, False) & "|hdr=" & lo.HeaderRowRange.Address(False, False) & "|body=" & lo.DataBodyRange.Address(False, False)
    Note2 "rc=" & CStr(lo.ListRows.Count) & "," & CStr(lo.ListColumns.Count) & "|col=" & lo.ListColumns("Qty").DataBodyRange.Address(False, False)
    WorksheetListObjectsAddInspectHeadersAndDataBody = Finish2()
End Function

Public Function ApplicationUnionAndRangeAreasIteration() As String
    Dim u As Range
    Set u = Application.Union(ActiveSheet.Range("A1:A2"), ActiveSheet.Range("C1:C2"))
    u.Value = 5
    Note2 "ac=" & CStr(u.Areas.Count) & ",addr=" & u.Address(False, False) & ",cnt=" & CStr(u.Count)
    Note2 "a=" & u.Areas(1).Address(False, False) & "|" & u.Areas(2).Address(False, False)
    Dim sum As Long, c As Range
    For Each c In u
        sum = sum + c.Value
    Next c
    Note2 "sum=" & CStr(sum)
    ApplicationUnionAndRangeAreasIteration = Finish2()
End Function

Public Function RangeValidationListAddReadAndDelete() As String
    ActiveSheet.Range("A1").Validation.Add Type:=3, Formula1:="Red,Green,Blue"
    Note2 "v=" & CStr(ActiveSheet.Range("A1").Validation.Type) & "|" & ActiveSheet.Range("A1").Validation.Formula1
    ActiveSheet.Range("A1").Validation.Delete
    On Error Resume Next
    Err.Clear
    Dim t As Long: t = ActiveSheet.Range("A1").Validation.Type
    Dim errNum As Long: errNum = Err.Number
    On Error GoTo 0
    Note2 "delErr=" & CStr(errNum)
    RangeValidationListAddReadAndDelete = Finish2()
End Function

Public Function RangeCharactersReadSliceAndReplaceText() As String
    ActiveSheet.Range("A1").Value = "Hello World"
    Note2 "c=" & CStr(ActiveSheet.Range("A1").Characters.Count) & "|" & ActiveSheet.Range("A1").Characters(7, 5).Text
    ActiveSheet.Range("A1").Characters(7, 5).Text = "Excel"
    Note2 "after=" & ActiveSheet.Range("A1").Value
    RangeCharactersReadSliceAndReplaceText = Finish2()
End Function

Public Function WorksheetFunctionTextJoinAndConcat() As String
    ActiveSheet.Range("A1").Value = "a"
    ActiveSheet.Range("A2").Value = ""
    ActiveSheet.Range("A3").Value = "b"
    ActiveSheet.Range("A4").Value = "c"
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "tj1=" & wf.TextJoin("-", True, ActiveSheet.Range("A1:A4"))
    Note2 "tj2=" & wf.TextJoin("-", False, ActiveSheet.Range("A1:A4"))
    Note2 "cat=" & wf.Concat(ActiveSheet.Range("A1:A4"), "!")
    WorksheetFunctionTextJoinAndConcat = Finish2()
End Function

Public Function WorksheetFunctionXLookupExactWildcardReverseAndDefault() As String
    ActiveSheet.Range("A1").Value = "k1": ActiveSheet.Range("B1").Value = 10
    ActiveSheet.Range("A2").Value = "k2": ActiveSheet.Range("B2").Value = 20
    ActiveSheet.Range("A3").Value = "k1": ActiveSheet.Range("B3").Value = 30
    ActiveSheet.Range("A4").Value = "alpha": ActiveSheet.Range("B4").Value = 40
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ks As Range: Set ks = ActiveSheet.Range("A1:A4")
    Dim vs As Range: Set vs = ActiveSheet.Range("B1:B4")
    Note2 "e=" & CStr(wf.XLookup("k1", ks, vs)) & "," & CStr(wf.XLookup("k1", ks, vs, -1, 0, -1))
    Note2 "w=" & CStr(wf.XLookup("alp*", ks, vs, -1, 2)) & ",nf=" & CStr(wf.XLookup("zzz", ks, vs, "none"))
    WorksheetFunctionXLookupExactWildcardReverseAndDefault = Finish2()
End Function

Public Function WorksheetFunctionMaxIfsAndMinIfs() As String
    ActiveSheet.Range("A1").Value = "x": ActiveSheet.Range("B1").Value = 10
    ActiveSheet.Range("A2").Value = "y": ActiveSheet.Range("B2").Value = 50
    ActiveSheet.Range("A3").Value = "x": ActiveSheet.Range("B3").Value = 30
    ActiveSheet.Range("A4").Value = "x": ActiveSheet.Range("B4").Value = 5
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ks As Range: Set ks = ActiveSheet.Range("A1:A4")
    Dim vs As Range: Set vs = ActiveSheet.Range("B1:B4")
    Note2 "mm=" & CStr(wf.MaxIfs(vs, ks, "x")) & "," & CStr(wf.MinIfs(vs, ks, "x")) & "," & CStr(wf.MaxIfs(vs, ks, "none"))
    WorksheetFunctionMaxIfsAndMinIfs = Finish2()
End Function

Public Function RangeFontStrikethroughAndIndentLevel() As String
    ActiveSheet.Range("A1").Value = "note"
    ActiveSheet.Range("A1").Font.Strikethrough = True
    ActiveSheet.Range("A1").IndentLevel = 3
    Note2 "on=" & CStr(ActiveSheet.Range("A1").Font.Strikethrough) & "," & CStr(ActiveSheet.Range("A1").IndentLevel)
    ActiveSheet.Range("A1").ClearFormats
    Note2 "off=" & CStr(ActiveSheet.Range("A1").Font.Strikethrough) & "," & CStr(ActiveSheet.Range("A1").IndentLevel)
    RangeFontStrikethroughAndIndentLevel = Finish2()
End Function

Public Function RangeSpecialCellsVisibleWithHiddenRowsAndAutoFilter() As String
    ActiveSheet.Range("A1").Value = "Grp": ActiveSheet.Range("B1").Value = "Val"
    ActiveSheet.Range("A2").Value = "a": ActiveSheet.Range("B2").Value = 10
    ActiveSheet.Range("A3").Value = "b": ActiveSheet.Range("B3").Value = 20
    ActiveSheet.Range("A4").Value = "a": ActiveSheet.Range("B4").Value = 30
    ActiveSheet.Range("A5").Value = "b": ActiveSheet.Range("B5").Value = 40
    ActiveSheet.Rows(3).Hidden = True
    Dim v1 As Range: Set v1 = ActiveSheet.Range("B2:B5").SpecialCells(12)
    Note2 "m=" & CStr(v1.Areas.Count) & "|" & v1.Address(False, False) & "|" & CStr(v1.Count)
    ActiveSheet.Rows(3).Hidden = False
    ActiveSheet.Range("A1:B5").AutoFilter Field:=1, Criteria1:="a"
    Dim v2 As Range: Set v2 = ActiveSheet.Range("B2:B5").SpecialCells(12)
    Dim sum As Long, c As Range
    For Each c In v2
        sum = sum + c.Value
    Next c
    Note2 "af=" & CStr(v2.Areas.Count) & "|" & v2.Address(False, False) & "|sum=" & CStr(sum)
    RangeSpecialCellsVisibleWithHiddenRowsAndAutoFilter = Finish2()
End Function

Public Function FormulaEvalIfMinMaxCountAverageAbsRound() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 25
    ActiveSheet.Range("A3").Value = 5
    ActiveSheet.Range("A4").Value = 40
    ActiveSheet.Range("B1").Formula = "=IF(A2>20, A2*2, A2+1)"
    ActiveSheet.Range("B2").Formula = "=IF(A3>=10, 1, 9)"
    ActiveSheet.Range("B3").Formula = "=MIN(A1:A4)+MAX(A1:A4)+COUNT(A1:A4)+AVERAGE(A1:A4)"
    ActiveSheet.Range("B4").Formula = "=ABS(-7.5)+ROUND(3.456, 2)"
    Note2 "if=" & CStr(ActiveSheet.Range("B1").Value) & "," & CStr(ActiveSheet.Range("B2").Value)
    Note2 "agg=" & CStr(ActiveSheet.Range("B3").Value) & "|ar=" & CStr(ActiveSheet.Range("B4").Value)
    FormulaEvalIfMinMaxCountAverageAbsRound = Finish2()
End Function

Public Function RangeFindLookInFormulasVsValues() As String
    ActiveSheet.Range("A1").Value = 12
    ActiveSheet.Range("A2").Formula = "=A1*3"
    ActiveSheet.Range("A3").Value = 99
    Dim f1 As Range: Set f1 = ActiveSheet.Range("A1:A3").Find(What:="A1*3", LookIn:=-4123, LookAt:=2)
    Dim f2 As Range: Set f2 = ActiveSheet.Range("A1:A3").Find(What:="36", LookIn:=-4163, LookAt:=1)
    Dim f3 As Range: Set f3 = ActiveSheet.Range("A1:A3").Find(What:="A1*3", LookIn:=-4163, LookAt:=2)
    Note2 "f=" & f1.Address(False, False) & "|v=" & f2.Address(False, False) & "|miss=" & CStr(f3 Is Nothing)
    RangeFindLookInFormulasVsValues = Finish2()
End Function

Public Function WorksheetFunctionLogSqrtPiSumSqAveDevDevSq() As String
    ActiveSheet.Range("A1").Value = 2
    ActiveSheet.Range("A2").Value = 4
    ActiveSheet.Range("A3").Value = 6
    ActiveSheet.Range("A4").Value = 8
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "l=" & CStr(wf.Round(wf.Ln(2.71828182845905), 6)) & "," & CStr(wf.Log10(1000)) & "," & CStr(wf.Log(8, 2)) & "," & CStr(wf.Round(wf.SqrtPi(4), 6))
    Note2 "s=" & CStr(wf.SumSq(ActiveSheet.Range("A1:A4"))) & "," & CStr(wf.AveDev(ActiveSheet.Range("A1:A4"))) & "," & CStr(wf.DevSq(ActiveSheet.Range("A1:A4")))
    WorksheetFunctionLogSqrtPiSumSqAveDevDevSq = Finish2()
End Function

Public Function WorksheetFunctionChooseAndIfError() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    ActiveSheet.Range("A1").Value = "k1"
    ActiveSheet.Range("A2").Value = "k2"
    Dim mHit As Variant: mHit = Application.Match("k2", ActiveSheet.Range("A1:A2"), 0)
    Dim mMiss As Variant: mMiss = Application.Match("zzz", ActiveSheet.Range("A1:A2"), 0)
    Note2 "ch=" & CStr(wf.Choose(2, "red", "green", "blue")) & "," & CStr(wf.Choose(3.9, 10, 20, 30))
    Note2 "ie=" & CStr(wf.IfError(mHit, -1)) & "," & CStr(wf.IfError(mMiss, -1))
    WorksheetFunctionChooseAndIfError = Finish2()
End Function

Public Function RangeFontAndInteriorColorIndex() As String
    Dim r As Range: Set r = ActiveSheet.Range("A1")
    Note2 "def=" & CStr(r.Font.ColorIndex) & "," & CStr(r.Interior.ColorIndex)
    r.Font.ColorIndex = 3
    r.Interior.ColorIndex = 6
    Note2 "set=" & CStr(r.Font.ColorIndex) & ":" & CStr(r.Font.Color) & "|" & CStr(r.Interior.ColorIndex) & ":" & CStr(r.Interior.Color)
    r.Interior.ColorIndex = -4142
    r.Font.ColorIndex = -4105
    Note2 "clr=" & CStr(r.Font.ColorIndex) & ":" & CStr(r.Font.Color) & "|" & CStr(r.Interior.ColorIndex) & ":" & CStr(r.Interior.Color)
    RangeFontAndInteriorColorIndex = Finish2()
End Function

Public Function WorksheetNextAndPreviousNavigation() As String
    Dim s1 As Worksheet: Set s1 = ActiveSheet
    Dim s2 As Worksheet: Set s2 = Worksheets.Add(After:=s1): s2.Name = "Mid"
    Dim s3 As Worksheet: Set s3 = Worksheets.Add(After:=s2): s3.Name = "Last"
    Note2 "n=" & s1.Next.Name & "," & s2.Next.Name & "," & CStr(s3.Next Is Nothing)
    Note2 "p=" & CStr(s1.Previous Is Nothing) & "," & s2.Previous.Name & "," & s3.Previous.Name
    WorksheetNextAndPreviousNavigation = Finish2()
End Function

Public Function RangeAddressR1C1AbsoluteAndRelative() As String
    Dim r As Range: Set r = ActiveSheet.Range("B2:D4")
    Note2 "abs=" & r.Address(True, True, -4150)
    Note2 "rel=" & r.Address(False, False, -4150, False, ActiveSheet.Range("A1"))
    Note2 "row=" & ActiveSheet.Rows(3).Address(True, True, -4150)
    Note2 "col=" & ActiveSheet.Columns(2).Address(True, True, -4150)
    RangeAddressR1C1AbsoluteAndRelative = Finish2()
End Function

Public Function RangeLockedAndFormulaHiddenDefaultsAndMixed() As String
    Dim r As Range: Set r = ActiveSheet.Range("A1:A2")
    Note2 "def=" & CStr(r.Locked) & "," & CStr(r.FormulaHidden)
    ActiveSheet.Range("A1").Locked = False
    ActiveSheet.Range("A2").FormulaHidden = True
    Note2 "mix=" & CStr(IsNull(r.Locked)) & "," & CStr(IsNull(r.FormulaHidden)) & "|" & CStr(ActiveSheet.Range("A1").Locked) & "," & CStr(ActiveSheet.Range("A2").FormulaHidden)
    r.Locked = True
    r.FormulaHidden = False
    Note2 "rst=" & CStr(r.Locked) & "," & CStr(r.FormulaHidden)
    RangeLockedAndFormulaHiddenDefaultsAndMixed = Finish2()
End Function

Public Function RangeColumnsAndRowsAutoFit() As String
    ActiveSheet.Range("A1").Value = "A very long heading text for autofit check"
    ActiveSheet.Columns("A").ColumnWidth = 2
    ActiveSheet.Columns("A").AutoFit
    ActiveSheet.Rows(1).RowHeight = 5
    ActiveSheet.Rows(1).AutoFit
    Note2 "w=" & CStr(ActiveSheet.Columns("A").ColumnWidth > 10) & "|h=" & CStr(ActiveSheet.Rows(1).RowHeight >= 14)
    RangeColumnsAndRowsAutoFit = Finish2()
End Function

Public Function ApplicationConvertFormulaA1AndR1C1() As String
    Dim r1c1 As String
    r1c1 = Application.ConvertFormula("=A1+$B$2", 1, -4150, , ActiveSheet.Range("C3"))
    Dim back As String
    back = Application.ConvertFormula(r1c1, -4150, 1, , ActiveSheet.Range("C3"))
    Note2 "to=" & r1c1 & "|back=" & back
    ApplicationConvertFormulaA1AndR1C1 = Finish2()
End Function

Public Function RangeBordersPerEdgeLineStyleAndMixedNull() As String
    Dim r As Range: Set r = ActiveSheet.Range("A1")
    Note2 "def=" & CStr(r.Borders.LineStyle)
    r.Borders(9).LineStyle = 1
    Note2 "e=" & CStr(r.Borders(9).LineStyle) & "," & CStr(r.Borders(8).LineStyle) & "|mix=" & CStr(IsNull(r.Borders.LineStyle))
    r.Borders.LineStyle = 1
    Note2 "all=" & CStr(r.Borders.LineStyle) & "," & CStr(r.Borders(7).LineStyle)
    r.ClearFormats
    Note2 "clr=" & CStr(r.Borders.LineStyle) & "," & CStr(r.Borders(9).LineStyle)
    RangeBordersPerEdgeLineStyleAndMixedNull = Finish2()
End Function

Public Function RangeNumberFormatLocalShrinkToFitAndOrientation() As String
    Dim r As Range: Set r = ActiveSheet.Range("A1:A2")
    ActiveSheet.Range("A1").NumberFormatLocal = "0.00"
    ActiveSheet.Range("A1").ShrinkToFit = True
    ActiveSheet.Range("A1").Orientation = 45
    Note2 "a1=" & ActiveSheet.Range("A1").NumberFormat & "|" & CStr(ActiveSheet.Range("A1").ShrinkToFit) & "|" & CStr(ActiveSheet.Range("A1").Orientation)
    Note2 "mix=" & CStr(IsNull(r.ShrinkToFit)) & "," & CStr(IsNull(r.Orientation))
    r.ClearFormats
    Note2 "clr=" & ActiveSheet.Range("A1").NumberFormatLocal & "|" & CStr(ActiveSheet.Range("A1").ShrinkToFit) & "|" & CStr(ActiveSheet.Range("A1").Orientation)
    RangeNumberFormatLocalShrinkToFitAndOrientation = Finish2()
End Function

Public Function RangeClearHyperlinksPreservesValue() As String
    ActiveSheet.Range("A1").Value = "Link1"
    ActiveSheet.Range("B1").Value = "Link2"
    ActiveSheet.Hyperlinks.Add Anchor:=ActiveSheet.Range("A1"), Address:="https://example.com/1", TextToDisplay:="Link1"
    ActiveSheet.Hyperlinks.Add Anchor:=ActiveSheet.Range("B1"), Address:="https://example.com/2", TextToDisplay:="Link2"
    Note2 "b=" & CStr(ActiveSheet.Hyperlinks.Count)
    ActiveSheet.Range("A1").ClearHyperlinks
    Note2 "a=" & CStr(ActiveSheet.Hyperlinks.Count) & "|" & ActiveSheet.Range("A1").Value & "|" & ActiveSheet.Hyperlinks(1).Address
    RangeClearHyperlinksPreservesValue = Finish2()
End Function

Public Function WorksheetNameValidationErrors() As String
    Dim s2 As Worksheet: Set s2 = Worksheets.Add(After:=ActiveSheet)
    s2.Name = "Report"
    Dim eDup As Long, eBad As Long, eEmpty As Long
    On Error Resume Next
    Err.Clear: s2.Name = "Sheet1": eDup = Err.Number
    Err.Clear: s2.Name = "Bad:Name": eBad = Err.Number
    Err.Clear: s2.Name = "": eEmpty = Err.Number
    On Error GoTo 0
    Note2 "e=" & CStr(eDup) & "," & CStr(eBad) & "," & CStr(eEmpty) & "|nm=" & s2.Name
    WorksheetNameValidationErrors = Finish2()
End Function

Public Function WorksheetFunctionIsTypePredicatesAndParity() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "n=" & CStr(wf.IsNumber(42)) & "," & CStr(wf.IsNumber("42")) & "," & CStr(wf.IsNumber(True))
    Note2 "t=" & CStr(wf.IsText("hi")) & "," & CStr(wf.IsText(5)) & "," & CStr(wf.IsNonText(5)) & "," & CStr(wf.IsNonText("hi"))
    Note2 "l=" & CStr(wf.IsLogical(False)) & "," & CStr(wf.IsLogical(0))
    Note2 "p=" & CStr(wf.IsEven(4.9)) & "," & CStr(wf.IsEven(3)) & "," & CStr(wf.IsOdd(-5.8)) & "," & CStr(wf.IsOdd(2))
    WorksheetFunctionIsTypePredicatesAndParity = Finish2()
End Function

Public Function WorksheetFunctionQuotientPermutFactDoubleFloorCeilingMath() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "q=" & CStr(wf.Quotient(17, 5)) & "," & CStr(wf.Quotient(-17, 5))
    Note2 "pf=" & CStr(wf.Permut(5, 3)) & "," & CStr(wf.FactDouble(6)) & "," & CStr(wf.FactDouble(7))
    Note2 "fc=" & CStr(wf.Floor_Math(-5.5, 2, 0)) & "," & CStr(wf.Floor_Math(-5.5, 2, 1)) & "," & CStr(wf.Ceiling_Math(-5.5, 2, 0)) & "," & CStr(wf.Ceiling_Math(-5.5, 2, 1))
    WorksheetFunctionQuotientPermutFactDoubleFloorCeilingMath = Finish2()
End Function

Public Function WorksheetFunctionInverseTrigAndHyperbolic() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "tr=" & CStr(wf.Round(wf.Asin(0.5), 6)) & "," & CStr(wf.Round(wf.Acos(0.5), 6)) & "," & CStr(wf.Round(wf.Atan2(1, 1), 6)) & "," & CStr(wf.Round(wf.Atan2(-1, 1), 6))
    Note2 "hy=" & CStr(wf.Round(wf.Sinh(1), 6)) & "," & CStr(wf.Round(wf.Cosh(1), 6)) & "," & CStr(wf.Round(wf.Tanh(1), 6))
    WorksheetFunctionInverseTrigAndHyperbolic = Finish2()
End Function

Public Function WorksheetFunctionTrimMeanAndSumX2Squares() As String
    ActiveSheet.Range("A1").Value = 1: ActiveSheet.Range("B1").Value = 2
    ActiveSheet.Range("A2").Value = 10: ActiveSheet.Range("B2").Value = 3
    ActiveSheet.Range("A3").Value = 20: ActiveSheet.Range("B3").Value = 4
    ActiveSheet.Range("A4").Value = 100: ActiveSheet.Range("B4").Value = 5
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim rx As Range: Set rx = ActiveSheet.Range("A1:A4")
    Dim ry As Range: Set ry = ActiveSheet.Range("B1:B4")
    Note2 "tm=" & CStr(wf.TrimMean(rx, 0.5))
    Note2 "sx=" & CStr(wf.SumX2MY2(rx, ry)) & "," & CStr(wf.SumX2PY2(rx, ry)) & "," & CStr(wf.SumXMY2(rx, ry))
    WorksheetFunctionTrimMeanAndSumX2Squares = Finish2()
End Function

Public Function RangeFormulaArrayAndHasArray() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 20
    ActiveSheet.Range("A3").Value = 30
    ActiveSheet.Range("B1").FormulaArray = "=SUM(A1:A3)"
    Note2 "on=" & CStr(ActiveSheet.Range("B1").HasArray) & "|" & ActiveSheet.Range("B1").FormulaArray & "|" & CStr(ActiveSheet.Range("B1").Value)
    ActiveSheet.Range("B1").ClearContents
    Note2 "off=" & CStr(ActiveSheet.Range("B1").HasArray) & "|" & CStr(IsEmpty(ActiveSheet.Range("B1").Value))
    RangeFormulaArrayAndHasArray = Finish2()
End Function

Public Function RangeFillUpAndFillLeftFormulaShift() As String
    ActiveSheet.Range("A1").Value = 1: ActiveSheet.Range("A2").Value = 2: ActiveSheet.Range("A3").Value = 3
    ActiveSheet.Range("B3").Formula = "=A3*10"
    ActiveSheet.Range("B1:B3").FillUp
    ActiveSheet.Range("E1").Value = 7
    ActiveSheet.Range("C1:E1").FillLeft
    Note2 "up=" & ActiveSheet.Range("B1").Formula & "=" & CStr(ActiveSheet.Range("B1").Value) & "," & CStr(ActiveSheet.Range("B2").Value)
    Note2 "left=" & CStr(ActiveSheet.Range("C1").Value) & "," & CStr(ActiveSheet.Range("D1").Value)
    RangeFillUpAndFillLeftFormulaShift = Finish2()
End Function

Public Function RangeInteriorPatternAndPatternColor() As String
    Dim r As Range: Set r = ActiveSheet.Range("A1")
    Note2 "def=" & CStr(r.Interior.Pattern)
    r.Interior.Color = 65535
    Note2 "col=" & CStr(r.Interior.Pattern) & "," & CStr(r.Interior.ColorIndex)
    r.Interior.Pattern = 12
    r.Interior.PatternColor = 255
    Note2 "pat=" & CStr(r.Interior.Pattern) & "," & CStr(r.Interior.PatternColor)
    r.Interior.Pattern = -4142
    Note2 "clr=" & CStr(r.Interior.Pattern) & "," & CStr(r.Interior.ColorIndex)
    RangeInteriorPatternAndPatternColor = Finish2()
End Function

Public Function RangeFontSubscriptAndSuperscriptExclusive() As String
    Dim r As Range: Set r = ActiveSheet.Range("A1")
    r.Font.Superscript = True
    Note2 "sup=" & CStr(r.Font.Superscript) & "," & CStr(r.Font.Subscript)
    r.Font.Subscript = True
    Note2 "sub=" & CStr(r.Font.Superscript) & "," & CStr(r.Font.Subscript)
    r.ClearFormats
    Note2 "clr=" & CStr(r.Font.Superscript) & "," & CStr(r.Font.Subscript)
    RangeFontSubscriptAndSuperscriptExclusive = Finish2()
End Function

Public Function WorksheetTabColorAndColorIndex() As String
    Dim ws As Worksheet: Set ws = ActiveSheet
    Note2 "def=" & CStr(ws.Tab.ColorIndex) & "," & CStr(ws.Tab.Color)
    ws.Tab.Color = 255
    Note2 "red=" & CStr(ws.Tab.Color) & "," & CStr(ws.Tab.ColorIndex)
    ws.Tab.ColorIndex = -4142
    Note2 "clr=" & CStr(ws.Tab.ColorIndex) & "," & CStr(ws.Tab.Color)
    WorksheetTabColorAndColorIndex = Finish2()
End Function

Public Function WorksheetTypeEnableCalculationAndPageBreaks() As String
    Dim ws As Worksheet: Set ws = ActiveSheet
    Note2 "def=" & CStr(ws.Type) & "," & CStr(ws.EnableCalculation) & "," & CStr(ws.DisplayPageBreaks)
    ws.EnableCalculation = False
    ws.DisplayPageBreaks = True
    Note2 "set=" & CStr(ws.EnableCalculation) & "," & CStr(ws.DisplayPageBreaks)
    WorksheetTypeEnableCalculationAndPageBreaks = Finish2()
End Function

Public Function WorkbookSavedReadOnlyAndHasPassword() As String
    Dim wb As Workbook: Set wb = ActiveWorkbook
    wb.Saved = True
    Note2 "s1=" & CStr(wb.Saved) & "," & CStr(wb.ReadOnly) & "," & CStr(wb.HasPassword)
    wb.Saved = False
    Note2 "s2=" & CStr(wb.Saved)
    WorkbookSavedReadOnlyAndHasPassword = Finish2()
End Function

Public Function WorksheetFunctionRomanAndArabic() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "r=" & wf.Roman(2024) & "," & wf.Roman(1999) & "," & wf.Roman(42)
    Note2 "a=" & CStr(wf.Arabic("MCMXCIX")) & "," & CStr(wf.Arabic("  mmxxiv ")) & "," & CStr(wf.Arabic("-XLII"))
    WorksheetFunctionRomanAndArabic = Finish2()
End Function

Public Function WorksheetFunctionBaseAndDecimal() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "b=" & wf.Base(255, 16) & "," & wf.Base(15, 2, 8) & "," & wf.Base(35, 36)
    Note2 "d=" & CStr(wf.Decimal("FF", 16)) & "," & CStr(wf.Decimal("10110", 2)) & "," & CStr(wf.Decimal("z", 36))
    WorksheetFunctionBaseAndDecimal = Finish2()
End Function

Public Function WorksheetFunctionBitwiseOpsAndShifts() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "b=" & CStr(wf.BitAnd(13, 25)) & "," & CStr(wf.BitOr(23, 10)) & "," & CStr(wf.BitXor(5, 3))
    Note2 "s=" & CStr(wf.BitLShift(4, 2)) & "," & CStr(wf.BitRShift(13, 2)) & "," & CStr(wf.BitLShift(16, -2))
    WorksheetFunctionBitwiseOpsAndShifts = Finish2()
End Function

Public Function WorksheetFunctionCovarianceForecastAndFisher() As String
    ActiveSheet.Range("A1").Value = 1: ActiveSheet.Range("B1").Value = 3
    ActiveSheet.Range("A2").Value = 2: ActiveSheet.Range("B2").Value = 5
    ActiveSheet.Range("A3").Value = 3: ActiveSheet.Range("B3").Value = 7
    ActiveSheet.Range("A4").Value = 4: ActiveSheet.Range("B4").Value = 9
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim rx As Range: Set rx = ActiveSheet.Range("A1:A4")
    Dim ry As Range: Set ry = ActiveSheet.Range("B1:B4")
    Note2 "c=" & CStr(wf.Covariance_P(rx, ry)) & "," & CStr(wf.Round(wf.Covariance_S(rx, ry), 6)) & "," & CStr(wf.Forecast(10, ry, rx))
    Note2 "f=" & CStr(wf.Round(wf.Fisher(0.5), 6)) & "," & CStr(wf.Round(wf.FisherInv(wf.Fisher(0.5)), 6))
    WorksheetFunctionCovarianceForecastAndFisher = Finish2()
End Function

Public Function ListObjectAddDeleteRowResizeAndRangeListObject() As String
    ActiveSheet.Range("A1").Value = "Item": ActiveSheet.Range("B1").Value = "Qty"
    ActiveSheet.Range("A2").Value = "Pen": ActiveSheet.Range("B2").Value = 10
    ActiveSheet.Range("A3").Value = "Book": ActiveSheet.Range("B3").Value = 20
    Dim lo As ListObject
    Set lo = ActiveSheet.ListObjects.Add(1, ActiveSheet.Range("A1:B3"), , 1)
    lo.Name = "InvTbl"
    Dim lr As Object: Set lr = lo.ListRows.Add
    lr.Range.Cells(1, 1).Value = "Bag"
    lr.Range.Cells(1, 2).Value = 30
    Note2 "add=" & CStr(lo.ListRows.Count) & "," & CStr(lr.Index) & "," & lr.Range.Address(False, False)
    lo.ListRows(2).Delete
    Note2 "del=" & CStr(lo.ListRows.Count) & "," & CStr(ActiveSheet.Range("A3").Value) & "," & CStr(ActiveSheet.Range("B3").Value)
    lo.Resize ActiveSheet.Range("A1:B4")
    Note2 "rsz=" & lo.Range.Address(False, False) & "|in=" & ActiveSheet.Range("B2").ListObject.Name & "|out=" & CStr(ActiveSheet.Range("D5").ListObject Is Nothing)
    ListObjectAddDeleteRowResizeAndRangeListObject = Finish2()
End Function

Public Function RangeNoteTextAndClearNotes() As String
    Dim r As Range: Set r = ActiveSheet.Range("A1")
    r.NoteText "first note"
    Note2 "n1=" & r.NoteText & "|c=" & r.Comment.Text
    r.ClearNotes
    Note2 "n2=[" & r.NoteText & "]|none=" & CStr(r.Comment Is Nothing)
    RangeNoteTextAndClearNotes = Finish2()
End Function

Public Function WorksheetFunctionStandardizeAndNormDist() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "std=" & CStr(wf.Standardize(42, 40, 2))
    Note2 "ns=" & CStr(wf.Round(wf.Norm_S_Dist(0, True), 6)) & "," & CStr(wf.Round(wf.Norm_S_Dist(1.96, True), 6)) & "," & CStr(wf.Round(wf.Norm_S_Dist(0, False), 6))
    Note2 "nd=" & CStr(wf.Round(wf.Norm_Dist(42, 40, 2, True), 6)) & "," & CStr(wf.Round(wf.Norm_Dist(42, 40, 2, False), 6))
    WorksheetFunctionStandardizeAndNormDist = Finish2()
End Function

Public Function WorksheetFunctionErfErfcDeltaAndGeStep() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "e=" & CStr(wf.Round(wf.Erf(0.5), 6)) & "," & CStr(wf.Round(wf.Erf(0.25, 0.75), 6)) & "," & CStr(wf.Round(wf.Erfc(1), 6))
    Note2 "dg=" & CStr(wf.Delta(5, 5)) & "," & CStr(wf.Delta(5, 4)) & "," & CStr(wf.Delta(0)) & "," & CStr(wf.GeStep(5, 4)) & "," & CStr(wf.GeStep(3, 4)) & "," & CStr(wf.GeStep(0))
    WorksheetFunctionErfErfcDeltaAndGeStep = Finish2()
End Function

Public Function WorksheetFunctionEngineeringRadixConversions() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "bin=" & CStr(wf.Bin2Dec("1101")) & "," & CStr(wf.Bin2Dec("1111111111")) & "," & wf.Dec2Bin(13, 6) & "," & wf.Dec2Bin(-1)
    Note2 "hex=" & CStr(wf.Hex2Dec("FF")) & "," & CStr(wf.Hex2Dec("FFFFFFFFFE")) & "," & wf.Dec2Hex(255, 4) & "," & wf.Dec2Hex(-2)
    Note2 "oct=" & CStr(wf.Oct2Dec("77")) & "," & wf.Dec2Oct(63, 4) & "," & wf.Dec2Oct(-1)
    WorksheetFunctionEngineeringRadixConversions = Finish2()
End Function

Public Function WorksheetFunctionOddEvenAndMDeterm() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "oe=" & CStr(wf.Odd(1.5)) & "," & CStr(wf.Odd(-1.5)) & "," & CStr(wf.Odd(0)) & "," & CStr(wf.Even(1.5)) & "," & CStr(wf.Even(-1.5)) & "," & CStr(wf.Even(0))
    ActiveSheet.Range("A1").Value = 1: ActiveSheet.Range("B1").Value = 2: ActiveSheet.Range("C1").Value = 3
    ActiveSheet.Range("A2").Value = 0: ActiveSheet.Range("B2").Value = 4: ActiveSheet.Range("C2").Value = 5
    ActiveSheet.Range("A3").Value = 1: ActiveSheet.Range("B3").Value = 0: ActiveSheet.Range("C3").Value = 6
    Note2 "det=" & CStr(wf.Round(wf.MDeterm(ActiveSheet.Range("A1:B2")), 6)) & "," & CStr(wf.Round(wf.MDeterm(ActiveSheet.Range("A1:C3")), 6))
    WorksheetFunctionOddEvenAndMDeterm = Finish2()
End Function

Public Function WorksheetFunctionSkewSkewPAndKurt() As String
    ActiveSheet.Range("A1").Value = 3
    ActiveSheet.Range("A2").Value = 4
    ActiveSheet.Range("A3").Value = 5
    ActiveSheet.Range("A4").Value = 2
    ActiveSheet.Range("A5").Value = 3
    ActiveSheet.Range("A6").Value = 4
    ActiveSheet.Range("A7").Value = 5
    ActiveSheet.Range("A8").Value = 6
    ActiveSheet.Range("A9").Value = 4
    ActiveSheet.Range("A10").Value = 7
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim rng As Range: Set rng = ActiveSheet.Range("A1:A10")
    Note2 "sk=" & CStr(wf.Round(wf.Skew(rng), 6)) & "," & CStr(wf.Round(wf.Skew_P(rng), 6)) & "," & CStr(wf.Round(wf.Kurt(rng), 6))
    WorksheetFunctionSkewSkewPAndKurt = Finish2()
End Function

Public Function WorksheetFunctionPercentileQuartileExcAndPercentRank() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 20
    ActiveSheet.Range("A3").Value = 30
    ActiveSheet.Range("A4").Value = 40
    ActiveSheet.Range("A5").Value = 50
    ActiveSheet.Range("A6").Value = 60
    ActiveSheet.Range("A7").Value = 70
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim rng As Range: Set rng = ActiveSheet.Range("A1:A7")
    Note2 "pe=" & CStr(wf.Percentile_Exc(rng, 0.25)) & "," & CStr(wf.Percentile_Exc(rng, 0.5)) & "," & CStr(wf.Quartile_Exc(rng, 3))
    Note2 "pr=" & CStr(wf.PercentRank_Inc(rng, 40)) & "," & CStr(wf.PercentRank_Inc(rng, 25, 4))
    WorksheetFunctionPercentileQuartileExcAndPercentRank = Finish2()
End Function

Public Function WorksheetFunctionFinancialNpvPvFvAndPmt() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    ActiveSheet.Range("A1").Value = 3000
    ActiveSheet.Range("A2").Value = 4200
    ActiveSheet.Range("A3").Value = 6800
    Note2 "npv=" & CStr(wf.Round(wf.Npv(0.1, ActiveSheet.Range("A1:A3")), 4))
    Note2 "pfp=" & CStr(wf.Round(wf.Pv(0.05, 10, -100), 4)) & "," & CStr(wf.Round(wf.Fv(0.05, 10, -100, -1000, 1), 4)) & "," & CStr(wf.Round(wf.Pmt(0.05, 10, 1000), 4))
    WorksheetFunctionFinancialNpvPvFvAndPmt = Finish2()
End Function

Public Function WorksheetFunctionDaysDays360AndWeekNum() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim d1 As Date: d1 = DateSerial(2024, 1, 31)
    Dim d2 As Date: d2 = DateSerial(2024, 3, 31)
    Note2 "d=" & CStr(wf.Days(d2, d1)) & "," & CStr(wf.Days360(d1, d2, False)) & "," & CStr(wf.Days360(d1, d2, True))
    Note2 "w=" & CStr(wf.IsoWeekNum(DateSerial(2024, 1, 1))) & "," & CStr(wf.IsoWeekNum(DateSerial(2023, 1, 1))) & "," & CStr(wf.WeekNum(DateSerial(2024, 1, 7), 1)) & "," & CStr(wf.WeekNum(DateSerial(2024, 1, 7), 2))
    WorksheetFunctionDaysDays360AndWeekNum = Finish2()
End Function

Public Function WorksheetFunctionMMultAndMInverse() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    ActiveSheet.Range("A1").Value = 4: ActiveSheet.Range("B1").Value = 7
    ActiveSheet.Range("A2").Value = 2: ActiveSheet.Range("B2").Value = 6
    ActiveSheet.Range("D1:E2").Value = wf.MInverse(ActiveSheet.Range("A1:B2"))
    ActiveSheet.Range("G1:H2").Value = wf.MMult(ActiveSheet.Range("A1:B2"), ActiveSheet.Range("D1:E2"))
    Note2 "inv=" & CStr(wf.Round(ActiveSheet.Range("D1").Value, 6)) & "," & CStr(wf.Round(ActiveSheet.Range("E1").Value, 6)) & "," & CStr(wf.Round(ActiveSheet.Range("D2").Value, 6)) & "," & CStr(wf.Round(ActiveSheet.Range("E2").Value, 6))
    Note2 "id=" & CStr(wf.Round(ActiveSheet.Range("G1").Value, 6)) & "," & CStr(wf.Round(ActiveSheet.Range("H1").Value, 6)) & "," & CStr(wf.Round(ActiveSheet.Range("G2").Value, 6)) & "," & CStr(wf.Round(ActiveSheet.Range("H2").Value, 6))
    WorksheetFunctionMMultAndMInverse = Finish2()
End Function

Public Function WorksheetFunctionEDateEoMonthWorkDayNetworkDays() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    ActiveSheet.Range("A1").Value = DateSerial(2024, 1, 1)
    Note2 "em=" & CStr(wf.EDate(DateSerial(2024, 1, 31), 1)) & "," & CStr(wf.EoMonth(DateSerial(2024, 1, 15), 1))
    Note2 "wd=" & CStr(wf.WorkDay(DateSerial(2023, 12, 29), 2, ActiveSheet.Range("A1"))) & "," & CStr(wf.NetworkDays(DateSerial(2023, 12, 29), DateSerial(2024, 1, 5), ActiveSheet.Range("A1")))
    WorksheetFunctionEDateEoMonthWorkDayNetworkDays = Finish2()
End Function

Public Function WorksheetFunctionEffectNominalDollarDeDollarFr() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "en=" & CStr(wf.Round(wf.Effect(0.0525, 4), 6)) & "," & CStr(wf.Round(wf.Nominal(wf.Effect(0.0525, 4), 4), 6))
    Note2 "df=" & CStr(wf.Round(wf.DollarDe(1.02, 16), 6)) & "," & CStr(wf.Round(wf.DollarFr(1.125, 16), 6))
    WorksheetFunctionEffectNominalDollarDeDollarFr = Finish2()
End Function

Public Function WorksheetFunctionSlnSydDdbAndNPer() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "dep=" & CStr(wf.Sln(30000, 7500, 10)) & "," & CStr(wf.Round(wf.Syd(30000, 7500, 10, 1), 4)) & "," & CStr(wf.Round(wf.Ddb(2400, 300, 10, 2), 4))
    Note2 "np=" & CStr(wf.Round(wf.NPer(0.01, -100, 1000), 4))
    WorksheetFunctionSlnSydDdbAndNPer = Finish2()
End Function

Public Function WorksheetFunctionBinomPoissonExponDist() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "b=" & CStr(wf.Round(wf.Binom_Dist(6, 10, 0.5, False), 6)) & "," & CStr(wf.Round(wf.Binom_Dist(6, 10, 0.5, True), 6))
    Note2 "pe=" & CStr(wf.Round(wf.Poisson_Dist(2, 5, False), 6)) & "," & CStr(wf.Round(wf.Poisson_Dist(2, 5, True), 6)) & "," & CStr(wf.Round(wf.Expon_Dist(0.2, 10, True), 6))
    WorksheetFunctionBinomPoissonExponDist = Finish2()
End Function

Public Function WorksheetFunctionNormInvAndConfidenceNorm() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "ni=" & CStr(wf.Round(wf.Norm_S_Inv(0.975), 5)) & "," & CStr(wf.Round(wf.Norm_Inv(0.5, 40, 2), 5)) & "," & CStr(wf.Round(wf.Confidence_Norm(0.05, 2.5, 50), 5))
    WorksheetFunctionNormInvAndConfidenceNorm = Finish2()
End Function

Public Function WorksheetFunctionCombinaPermutationaGamma() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "cp=" & CStr(wf.Combina(4, 3)) & "," & CStr(wf.Permutationa(3, 2))
    Note2 "g=" & CStr(wf.Round(wf.Gamma(5), 6)) & "," & CStr(wf.Round(wf.Gamma(2.5), 6)) & "," & CStr(wf.Round(wf.GammaLn(4), 6))
    WorksheetFunctionCombinaPermutationaGamma = Finish2()
End Function

Public Function WorksheetFunctionUnicharUnicodeNumberValueXor() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "u=" & wf.Unichar(65) & "," & CStr(wf.Unicode("A")) & "," & CStr(wf.Unicode(wf.Unichar(945)))
    Note2 "nx=" & CStr(wf.NumberValue("2.500,27", ",", ".")) & "," & CStr(wf.NumberValue("9%%")) & "|" & CStr(wf.Xor(True, False)) & "," & CStr(wf.Xor(True, True))
    WorksheetFunctionUnicharUnicodeNumberValueXor = Finish2()
End Function

Public Function WorksheetFunctionSecCscCotAndInverseHyp() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "t=" & CStr(wf.Round(wf.Sec(1), 6)) & "," & CStr(wf.Round(wf.Csc(1), 6)) & "," & CStr(wf.Round(wf.Cot(1), 6))
    Note2 "h=" & CStr(wf.Round(wf.Asinh(1), 6)) & "," & CStr(wf.Round(wf.Acosh(2), 6)) & "," & CStr(wf.Round(wf.Atanh(0.5), 6))
    WorksheetFunctionSecCscCotAndInverseHyp = Finish2()
End Function

Public Function WorksheetFunctionComplexImRealImaginaryImAbs() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim z1 As String: z1 = wf.Complex(3, 4)
    Dim z2 As String: z2 = wf.Complex(0, -1, "j")
    Note2 "c=" & z1 & "|" & z2 & "|" & wf.Complex(5, 0)
    Note2 "p=" & CStr(wf.ImReal(z1)) & "," & CStr(wf.Imaginary(z1)) & "," & CStr(wf.ImAbs(z1)) & "|" & CStr(wf.Imaginary(z2))
    WorksheetFunctionComplexImRealImaginaryImAbs = Finish2()
End Function

Public Function WorksheetFunctionCrossBaseConversions() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "hb=" & wf.Hex2Bin("F", 8) & "," & wf.Hex2Oct("FF", 4)
    Note2 "ob=" & wf.Oct2Bin("12", 6) & "," & wf.Oct2Hex("77", 4)
    Note2 "bh=" & wf.Bin2Hex("11111011", 4) & "," & wf.Bin2Oct("1001", 3)
    WorksheetFunctionCrossBaseConversions = Finish2()
End Function

Public Function WorksheetFunctionPearsonAndSteyx() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ws As Object: Set ws = ActiveSheet
    ws.Range("A1").Value = 2: ws.Range("A2").Value = 3: ws.Range("A3").Value = 9: ws.Range("A4").Value = 1: ws.Range("A5").Value = 8
    ws.Range("B1").Value = 6: ws.Range("B2").Value = 5: ws.Range("B3").Value = 11: ws.Range("B4").Value = 7: ws.Range("B5").Value = 5
    Note2 "ps=" & CStr(wf.Round(wf.Pearson(ws.Range("A1:A5"), ws.Range("B1:B5")), 6)) & "," & CStr(wf.Round(wf.Steyx(ws.Range("B1:B5"), ws.Range("A1:A5")), 6))
    WorksheetFunctionPearsonAndSteyx = Finish2()
End Function

Public Function WorksheetFunctionIsoCeilingMultinomialSeriesSum() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ws As Object: Set ws = ActiveSheet
    ws.Range("A1").Value = 1: ws.Range("A2").Value = 2: ws.Range("A3").Value = 3
    Note2 "ic=" & CStr(wf.Iso_Ceiling(4.3)) & "," & CStr(wf.Iso_Ceiling(-4.3, 2)) & "," & CStr(wf.Iso_Ceiling(4.3, -2))
    Note2 "ms=" & CStr(wf.Multinomial(2, 3, 4)) & "," & CStr(wf.SeriesSum(2, 1, 2, ws.Range("A1:A3")))
    WorksheetFunctionIsoCeilingMultinomialSeriesSum = Finish2()
End Function

Public Function WorksheetFunctionErfCAndWeibullDist() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "e=" & CStr(wf.Round(wf.ErfC(1), 6)) & "," & CStr(wf.Round(wf.ErfC(0), 6))
    Note2 "w=" & CStr(wf.Round(wf.Weibull_Dist(105, 20, 100, True), 6)) & "," & CStr(wf.Round(wf.Weibull_Dist(105, 20, 100, False), 6))
    WorksheetFunctionErfCAndWeibullDist = Finish2()
End Function

Public Function WorksheetFunctionLogNormAndNegBinomDist() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "ln=" & CStr(wf.Round(wf.LogNorm_Dist(4, 3.5, 1.2, True), 6)) & "," & CStr(wf.Round(wf.LogNorm_Dist(4, 3.5, 1.2, False), 6)) & "," & CStr(wf.Round(wf.LogNorm_Inv(0.5, 3.5, 1.2), 5))
    Note2 "nb=" & CStr(wf.Round(wf.NegBinom_Dist(10, 5, 0.25, False), 6)) & "," & CStr(wf.Round(wf.NegBinom_Dist(10, 5, 0.25, True), 6))
    WorksheetFunctionLogNormAndNegBinomDist = Finish2()
End Function

Public Function WorksheetFunctionHypGeomAndGammaDist() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "hg=" & CStr(wf.Round(wf.HypGeom_Dist(1, 4, 8, 20, False), 6)) & "," & CStr(wf.Round(wf.HypGeom_Dist(1, 4, 8, 20, True), 6))
    Note2 "gd=" & CStr(wf.Round(wf.Gamma_Dist(10, 9, 2, False), 6)) & "," & CStr(wf.Round(wf.Gamma_Dist(10, 9, 2, True), 6)) & "," & CStr(wf.Round(wf.Gamma_Dist(25, 4, 2, True), 6))
    WorksheetFunctionHypGeomAndGammaDist = Finish2()
End Function

Public Function WorksheetFunctionChisqDistAndRT() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "c=" & CStr(wf.Round(wf.Chisq_Dist(0.5, 1, True), 6)) & "," & CStr(wf.Round(wf.Chisq_Dist(2, 3, False), 6)) & "," & CStr(wf.Round(wf.Chisq_Dist_RT(18.307, 10), 6))
    WorksheetFunctionChisqDistAndRT = Finish2()
End Function

Public Function WorksheetFunctionIPmtPPmtAndDb() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "ip=" & CStr(wf.Round(wf.IPmt(0.1 / 12, 1, 36, 8000), 4)) & "," & CStr(wf.Round(wf.PPmt(0.1 / 12, 1, 36, 8000), 4))
    Note2 "db=" & CStr(wf.Round(wf.Db(1000000, 100000, 6, 1, 7), 2)) & "," & CStr(wf.Round(wf.Db(1000000, 100000, 6, 2, 7), 2)) & "," & CStr(wf.Round(wf.Db(1000000, 100000, 6, 7, 7), 2))
    WorksheetFunctionIPmtPPmtAndDb = Finish2()
End Function

Public Function WorksheetFunctionPDurationRriAndCumIPmtCumPrinc() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "pr=" & CStr(wf.Round(wf.PDuration(0.025, 2000, 2200), 5)) & "," & CStr(wf.Round(wf.Rri(8, 10000, 11000), 6))
    Note2 "cm=" & CStr(wf.Round(wf.CumIPmt(0.09 / 12, 30 * 12, 125000, 13, 24, 0), 2)) & "," & CStr(wf.Round(wf.CumPrinc(0.09 / 12, 30 * 12, 125000, 13, 24, 0), 2))
    WorksheetFunctionPDurationRriAndCumIPmtCumPrinc = Finish2()
End Function

Public Function WorksheetFunctionComplexArithAndConjugate() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "ca=" & wf.ImSum("3+4i", "5-3i") & "|" & wf.ImSub("13+4i", "5+3i") & "|" & wf.ImProduct("3+4i", "5-3i") & "|" & wf.ImDiv("-5+10i", "1+2i")
    Note2 "cj=" & wf.ImConjugate("3+4j") & "|" & CStr(wf.Round(wf.ImArgument("3+4i"), 6))
    WorksheetFunctionComplexArithAndConjugate = Finish2()
End Function

Public Function WorksheetFunctionComplexSqrtPowerExpLn() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim s1 As String: s1 = wf.ImSqrt("3+4i")
    Dim p1 As String: p1 = wf.ImPower("1+i", 4)
    Dim e1 As String: e1 = wf.ImExp("1+2i")
    Dim l1 As String: l1 = wf.ImLn("3+4i")
    Note2 "sp=" & CStr(wf.Round(wf.ImReal(s1), 5)) & "," & CStr(wf.Round(wf.Imaginary(s1), 5)) & "|" & CStr(wf.Round(wf.ImReal(p1), 5)) & "," & CStr(wf.Round(wf.Imaginary(p1), 5))
    Note2 "el=" & CStr(wf.Round(wf.ImReal(e1), 5)) & "," & CStr(wf.Round(wf.Imaginary(e1), 5)) & "|" & CStr(wf.Round(wf.ImReal(l1), 5)) & "," & CStr(wf.Round(wf.Imaginary(l1), 5))
    WorksheetFunctionComplexSqrtPowerExpLn = Finish2()
End Function

Public Function WorksheetFunctionComplexSinAndCos() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim s1 As String: s1 = wf.ImSin("1+i")
    Dim c1 As String: c1 = wf.ImCos("1+i")
    Note2 "sc=" & CStr(wf.Round(wf.ImReal(s1), 5)) & "," & CStr(wf.Round(wf.Imaginary(s1), 5)) & "|" & CStr(wf.Round(wf.ImReal(c1), 5)) & "," & CStr(wf.Round(wf.Imaginary(c1), 5))
    WorksheetFunctionComplexSinAndCos = Finish2()
End Function

Public Function WorksheetFunctionRateIrrAndMIrr() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ws As Object: Set ws = ActiveSheet
    ws.Range("A1").Value = -120000
    ws.Range("A2").Value = 39000
    ws.Range("A3").Value = 30000
    ws.Range("A4").Value = 21000
    ws.Range("A5").Value = 37000
    ws.Range("A6").Value = 46000
    Note2 "r=" & CStr(wf.Round(wf.Rate(48, -200, 8000), 6))
    Note2 "im=" & CStr(wf.Round(wf.Irr(ws.Range("A1:A6")), 6)) & "," & CStr(wf.Round(wf.MIrr(ws.Range("A1:A6"), 0.1, 0.12), 6))
    WorksheetFunctionRateIrrAndMIrr = Finish2()
End Function

Public Function WorksheetFunctionBetaDist() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "b=" & CStr(wf.Round(wf.Beta_Dist(2, 8, 10, True, 1, 3), 6)) & "," & CStr(wf.Round(wf.Beta_Dist(2, 8, 10, False, 1, 3), 6)) & "," & CStr(wf.Round(wf.Beta_Dist(0.4, 2, 5, True), 6))
    WorksheetFunctionBetaDist = Finish2()
End Function

Public Function WorksheetFunctionTDist2TAndRT() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "t=" & CStr(wf.Round(wf.T_Dist(1.96, 10, True), 6)) & "," & CStr(wf.Round(wf.T_Dist(1.96, 10, False), 6)) & "," & CStr(wf.Round(wf.T_Dist_2T(1.96, 10), 6)) & "," & CStr(wf.Round(wf.T_Dist_RT(1.96, 10), 6))
    WorksheetFunctionTDist2TAndRT = Finish2()
End Function

Public Function WorksheetFunctionFDistAndRT() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "f=" & CStr(wf.Round(wf.F_Dist(3.5, 6, 4, True), 6)) & "," & CStr(wf.Round(wf.F_Dist(3.5, 6, 4, False), 6)) & "," & CStr(wf.Round(wf.F_Dist_RT(3.5, 6, 4), 6))
    WorksheetFunctionFDistAndRT = Finish2()
End Function

Public Function WorksheetFunctionGammaInvAndChisqInv() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "gc=" & CStr(wf.Round(wf.Gamma_Inv(0.5, 9, 2), 5)) & "," & CStr(wf.Round(wf.Chisq_Inv(0.95, 10), 5)) & "," & CStr(wf.Round(wf.Chisq_Inv_RT(0.05, 10), 5))
    WorksheetFunctionGammaInvAndChisqInv = Finish2()
End Function

Public Function WorksheetFunctionTInvAndTInv2T() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "ti=" & CStr(wf.Round(wf.T_Inv(0.975, 10), 5)) & "," & CStr(wf.Round(wf.T_Inv(0.025, 10), 5)) & "," & CStr(wf.Round(wf.T_Inv_2T(0.05, 10), 5))
    WorksheetFunctionTInvAndTInv2T = Finish2()
End Function

Public Function WorksheetFunctionBesselJAndBesselI() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "bj=" & CStr(wf.Round(wf.BesselJ(1.9, 2), 6)) & "," & CStr(wf.Round(wf.BesselJ(0.5, 0), 6))
    Note2 "bi=" & CStr(wf.Round(wf.BesselI(1.5, 1), 6)) & "," & CStr(wf.Round(wf.BesselI(2, 0), 6))
    WorksheetFunctionBesselJAndBesselI = Finish2()
End Function

Public Function WorksheetFunctionConvertUnits() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "tmp=" & CStr(wf.Convert(100, "C", "F")) & "," & CStr(wf.Convert(68, "F", "C")) & "," & CStr(wf.Convert(0, "C", "K"))
    Note2 "dm=" & CStr(wf.Round(wf.Convert(1, "mi", "km"), 5)) & "," & CStr(wf.Round(wf.Convert(10, "kg", "lbm"), 5)) & "," & CStr(wf.Convert(2, "hr", "sec"))
    WorksheetFunctionConvertUnits = Finish2()
End Function

Public Function WorksheetFunctionBetaInv() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "bi=" & CStr(wf.Round(wf.Beta_Inv(0.5, 2, 5), 5)) & "," & CStr(wf.Round(wf.Beta_Inv(0.75, 8, 10, 1, 3), 5))
    WorksheetFunctionBetaInv = Finish2()
End Function

Public Function WorksheetFunctionFInvAndRT() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "fi=" & CStr(wf.Round(wf.F_Inv(0.95, 6, 4), 5)) & "," & CStr(wf.Round(wf.F_Inv_RT(0.05, 6, 4), 5)) & "," & CStr(wf.Round(wf.F_Inv(0.5, 3, 8), 5))
    WorksheetFunctionFInvAndRT = Finish2()
End Function

Public Function WorksheetFunctionBinomInvAndRange() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "bn=" & CStr(wf.Binom_Inv(10, 0.5, 0.75)) & "," & CStr(wf.Binom_Inv(20, 0.3, 0.9))
    Note2 "rg=" & CStr(wf.Round(wf.Binom_Dist_Range(10, 0.5, 4), 6)) & "," & CStr(wf.Round(wf.Binom_Dist_Range(10, 0.5, 3, 6), 6))
    WorksheetFunctionBinomInvAndRange = Finish2()
End Function

Public Function WorksheetFunctionComplexTanCotSecCsc() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim t1 As String: t1 = wf.ImTan("1+i")
    Dim ct1 As String: ct1 = wf.ImCot("1+i")
    Dim sc1 As String: sc1 = wf.ImSec("1+i")
    Dim cs1 As String: cs1 = wf.ImCsc("1+i")
    Note2 "tc=" & CStr(wf.Round(wf.ImReal(t1), 5)) & "," & CStr(wf.Round(wf.Imaginary(t1), 5)) & "|" & CStr(wf.Round(wf.ImReal(ct1), 5)) & "," & CStr(wf.Round(wf.Imaginary(ct1), 5))
    Note2 "sc=" & CStr(wf.Round(wf.ImReal(sc1), 5)) & "," & CStr(wf.Round(wf.Imaginary(sc1), 5)) & "|" & CStr(wf.Round(wf.ImReal(cs1), 5)) & "," & CStr(wf.Round(wf.Imaginary(cs1), 5))
    WorksheetFunctionComplexTanCotSecCsc = Finish2()
End Function

Public Function WorksheetFunctionComplexSinhCoshSechCsch() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim sh1 As String: sh1 = wf.ImSinh("1+i")
    Dim ch1 As String: ch1 = wf.ImCosh("1+i")
    Dim se1 As String: se1 = wf.ImSech("1+i")
    Dim cs1 As String: cs1 = wf.ImCsch("1+i")
    Note2 "sh=" & CStr(wf.Round(wf.ImReal(sh1), 5)) & "," & CStr(wf.Round(wf.Imaginary(sh1), 5)) & "|" & CStr(wf.Round(wf.ImReal(ch1), 5)) & "," & CStr(wf.Round(wf.Imaginary(ch1), 5))
    Note2 "se=" & CStr(wf.Round(wf.ImReal(se1), 5)) & "," & CStr(wf.Round(wf.Imaginary(se1), 5)) & "|" & CStr(wf.Round(wf.ImReal(cs1), 5)) & "," & CStr(wf.Round(wf.Imaginary(cs1), 5))
    WorksheetFunctionComplexSinhCoshSechCsch = Finish2()
End Function

Public Function WorksheetFunctionComplexLog10AndLog2() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim l10 As String: l10 = wf.ImLog10("3+4i")
    Dim l2 As String: l2 = wf.ImLog2("3+4i")
    Note2 "lg=" & CStr(wf.Round(wf.ImReal(l10), 5)) & "," & CStr(wf.Round(wf.Imaginary(l10), 5)) & "|" & CStr(wf.Round(wf.ImReal(l2), 5)) & "," & CStr(wf.Round(wf.Imaginary(l2), 5))
    WorksheetFunctionComplexLog10AndLog2 = Finish2()
End Function

Public Function WorksheetFunctionHyperbolicAndAcot() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "h=" & CStr(wf.Round(wf.Csch(1.5), 6)) & "," & CStr(wf.Round(wf.Sech(1.5), 6)) & "," & CStr(wf.Round(wf.Coth(1.5), 6))
    Note2 "a=" & CStr(wf.Round(wf.Acot(2), 6)) & "," & CStr(wf.Round(wf.Acot(-2), 6)) & "," & CStr(wf.Round(wf.Acot(0), 6)) & "," & CStr(wf.Round(wf.Acoth(2), 6))
    WorksheetFunctionHyperbolicAndAcot = Finish2()
End Function

Public Function WorksheetFunctionGaussPhiAndMUnit() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim m As Variant: m = wf.MUnit(3)
    Note2 "gp=" & CStr(wf.Round(wf.Gauss(1.96), 6)) & "," & CStr(wf.Round(wf.Gauss(-1), 6)) & "," & CStr(wf.Round(wf.Phi(0), 6)) & "," & CStr(wf.Round(wf.Phi(1.5), 6))
    Note2 "mu=" & CStr(m(1, 1)) & "," & CStr(m(1, 2)) & "," & CStr(m(2, 2)) & "," & CStr(m(3, 3))
    WorksheetFunctionGaussPhiAndMUnit = Finish2()
End Function

Public Function WorksheetFunctionConfidenceTAndZTest() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ws As Object: Set ws = ActiveSheet
    ws.Range("A1").Value = 3: ws.Range("A2").Value = 6: ws.Range("A3").Value = 7: ws.Range("A4").Value = 8: ws.Range("A5").Value = 6
    Note2 "ct=" & CStr(wf.Round(wf.Confidence_T(0.05, 2.5, 25), 5))
    Note2 "zt=" & CStr(wf.Round(wf.Z_Test(ws.Range("A1:A5"), 4), 6)) & "," & CStr(wf.Round(wf.Z_Test(ws.Range("A1:A5"), 4, 2), 6))
    WorksheetFunctionConfidenceTAndZTest = Finish2()
End Function

Public Function WorksheetFunctionFTestTTestAndChisqTest() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ws As Object: Set ws = ActiveSheet
    ws.Range("A1").Value = 3: ws.Range("A2").Value = 4: ws.Range("A3").Value = 5: ws.Range("A4").Value = 8: ws.Range("A5").Value = 9
    ws.Range("B1").Value = 6: ws.Range("B2").Value = 19: ws.Range("B3").Value = 3: ws.Range("B4").Value = 2: ws.Range("B5").Value = 14
    ws.Range("C1").Value = 58: ws.Range("D1").Value = 35
    ws.Range("C2").Value = 11: ws.Range("D2").Value = 25
    ws.Range("E1").Value = 45.35: ws.Range("F1").Value = 47.65
    ws.Range("E2").Value = 17.56: ws.Range("F2").Value = 18.44
    Note2 "ft=" & CStr(wf.Round(wf.F_Test(ws.Range("A1:A5"), ws.Range("B1:B5")), 6))
    Note2 "tt=" & CStr(wf.Round(wf.T_Test(ws.Range("A1:A5"), ws.Range("B1:B5"), 2, 1), 5)) & "," & CStr(wf.Round(wf.T_Test(ws.Range("A1:A5"), ws.Range("B1:B5"), 2, 2), 5)) & "," & CStr(wf.Round(wf.T_Test(ws.Range("A1:A5"), ws.Range("B1:B5"), 1, 3), 5))
    Note2 "cs=" & CStr(wf.Round(wf.Chisq_Test(ws.Range("C1:D2"), ws.Range("E1:F2")), 6))
    WorksheetFunctionFTestTTestAndChisqTest = Finish2()
End Function

Public Function WorksheetFunctionVdb() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "v=" & CStr(wf.Round(wf.Vdb(2400, 300, 10, 0, 1), 2)) & "," & _
        CStr(wf.Round(wf.Vdb(2400, 300, 10, 0, 3, 1.5), 2)) & "," & _
        CStr(wf.Round(wf.Vdb(2400, 300, 10, 6, 10, 2, False), 2)) & "," & _
        CStr(wf.Round(wf.Vdb(2400, 300, 10, 6, 10, 2, True), 2))
    WorksheetFunctionVdb = Finish2()
End Function

Public Function WorksheetFunctionFvSchedule() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ws As Object: Set ws = ActiveSheet
    ws.Range("A1").Value = 0.09: ws.Range("A2").Value = 0.11: ws.Range("A3").Value = 0.1
    Note2 "fv=" & CStr(wf.Round(wf.FvSchedule(1000, ws.Range("A1:A3")), 4))
    WorksheetFunctionFvSchedule = Finish2()
End Function

Public Function WorksheetFunctionXnpvAndXirr() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ws As Object: Set ws = ActiveSheet
    ws.Range("A1").Value = -10000: ws.Range("B1").Value = DateSerial(2008, 1, 1)
    ws.Range("A2").Value = 2750: ws.Range("B2").Value = DateSerial(2008, 3, 1)
    ws.Range("A3").Value = 4250: ws.Range("B3").Value = DateSerial(2008, 10, 30)
    ws.Range("A4").Value = 3250: ws.Range("B4").Value = DateSerial(2009, 2, 15)
    ws.Range("A5").Value = 2750: ws.Range("B5").Value = DateSerial(2009, 4, 1)
    Note2 "xn=" & CStr(wf.Round(wf.Xnpv(0.09, ws.Range("A1:A5"), ws.Range("B1:B5")), 2))
    Note2 "xi=" & CStr(wf.Round(wf.Xirr(ws.Range("A1:A5"), ws.Range("B1:B5")), 5))
    WorksheetFunctionXnpvAndXirr = Finish2()
End Function

Public Function WorksheetFunctionYearFracAllBases() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim d1 As Date: d1 = DateSerial(2024, 1, 1)
    Dim d2 As Date: d2 = DateSerial(2024, 7, 30)
    Note2 "yf=" & CStr(wf.Round(wf.YearFrac(d1, d2, 0), 6)) & "," & _
        CStr(wf.Round(wf.YearFrac(d1, d2, 1), 6)) & "," & _
        CStr(wf.Round(wf.YearFrac(d1, d2, 2), 6)) & "," & _
        CStr(wf.Round(wf.YearFrac(d1, d2, 3), 6)) & "," & _
        CStr(wf.Round(wf.YearFrac(d1, d2, 4), 6))
    WorksheetFunctionYearFracAllBases = Finish2()
End Function

Public Function WorksheetFunctionDiscountSecurities() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim s As Date: s = DateSerial(2024, 1, 25)
    Dim m As Date: m = DateSerial(2024, 6, 15)
    Note2 "d=" & CStr(wf.Round(wf.Disc(s, m, 97.975, 100, 2), 6))
    Note2 "p=" & CStr(wf.Round(wf.PriceDisc(s, m, 0.0525, 100, 2), 4))
    Note2 "y=" & CStr(wf.Round(wf.YieldDisc(s, m, 97.975, 100, 2), 6))
    WorksheetFunctionDiscountSecurities = Finish2()
End Function

Public Function WorksheetFunctionIntRateAndReceived() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim s As Date: s = DateSerial(2024, 2, 15)
    Dim m As Date: m = DateSerial(2024, 5, 15)
    Note2 "ir=" & CStr(wf.Round(wf.IntRate(s, m, 1000000, 1014420, 2), 6))
    Note2 "rc=" & CStr(wf.Round(wf.Received(s, m, 1000000, 0.0575, 2), 2))
    WorksheetFunctionIntRateAndReceived = Finish2()
End Function

Public Function WorksheetFunctionProb() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ws As Object: Set ws = ActiveSheet
    ws.Range("A1").Value = 0: ws.Range("B1").Value = 0.2
    ws.Range("A2").Value = 1: ws.Range("B2").Value = 0.3
    ws.Range("A3").Value = 2: ws.Range("B3").Value = 0.1
    ws.Range("A4").Value = 3: ws.Range("B4").Value = 0.4
    Note2 "pr=" & CStr(wf.Round(wf.Prob(ws.Range("A1:A4"), ws.Range("B1:B4"), 2), 4)) & "," & _
        CStr(wf.Round(wf.Prob(ws.Range("A1:A4"), ws.Range("B1:B4"), 1, 3), 4))
    WorksheetFunctionProb = Finish2()
End Function

Public Function WorksheetFunctionPercentRankExc() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ws As Object: Set ws = ActiveSheet
    ws.Range("A1").Value = 1: ws.Range("A2").Value = 2: ws.Range("A3").Value = 3: ws.Range("A4").Value = 6: ws.Range("A5").Value = 10
    Note2 "pe=" & CStr(wf.PercentRank_Exc(ws.Range("A1:A5"), 3)) & "," & _
        CStr(wf.PercentRank_Exc(ws.Range("A1:A5"), 4.5, 4)) & "," & _
        CStr(wf.PercentRank_Exc(ws.Range("A1:A5"), 10))
    WorksheetFunctionPercentRankExc = Finish2()
End Function

Public Function WorksheetFunctionCeilingPreciseAndFloorPrecise() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note2 "cp=" & CStr(wf.Ceiling_Precise(4.3)) & "," & CStr(wf.Ceiling_Precise(-4.3)) & "," & CStr(wf.Ceiling_Precise(4.3, 2)) & "," & CStr(wf.Ceiling_Precise(-4.3, -2))
    Note2 "fp=" & CStr(wf.Floor_Precise(4.3)) & "," & CStr(wf.Floor_Precise(-4.3)) & "," & CStr(wf.Floor_Precise(-4.3, -2))
    WorksheetFunctionCeilingPreciseAndFloorPrecise = Finish2()
End Function

Public Function WorksheetFunctionAggregate() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim ws As Object: Set ws = ActiveSheet
    ws.Range("A1").Value = 10: ws.Range("A2").Value = 20: ws.Range("A3").Value = 30: ws.Range("A4").Value = 40: ws.Range("A5").Value = 50
    Note2 "ag=" & CStr(wf.Aggregate(1, 0, ws.Range("A1:A5"))) & "," & _
        CStr(wf.Aggregate(9, 0, ws.Range("A1:A5"))) & "," & _
        CStr(wf.Aggregate(12, 0, ws.Range("A1:A5"))) & "," & _
        CStr(wf.Aggregate(14, 0, ws.Range("A1:A5"), 2)) & "," & _
        CStr(wf.Aggregate(15, 0, ws.Range("A1:A5"), 2))
    WorksheetFunctionAggregate = Finish2()
End Function
