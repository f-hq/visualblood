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
