Attribute VB_Name = "ExcelScenarios"
Option Explicit

' Real-world Excel VBA host scenarios run in Microsoft Excel and on MockExcelHost.
' Each function starts from a clean workbook with one empty sheet named "Sheet1"
' (except where scenarios.json seeds initial cells) and returns a semicolon-joined log.

Private log As String

Private Sub Note(ByVal text As String)
    log = log & text & ";"
End Sub

Private Function Finish() As String
    Finish = log
    log = ""
End Function

Public Function WriteAndReadCell() As String
    ActiveSheet.Range("A1").Value = 42
    ActiveSheet.Range("B1").Value = "hello"
    ActiveSheet.Cells(2, 1).Value = True
    ActiveSheet.Cells(2, "B").Value = 3.5
    Note CStr(ActiveSheet.Cells(1, 1).Value)
    Note CStr(ActiveSheet.Cells(1, "B").Value)
    Note CStr(ActiveSheet.Range("A2").Value)
    Note CStr(ActiveSheet.Range("B2").Value)
    WriteAndReadCell = Finish()
End Function

Public Function RangeValue2DArray() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("B1").Value = 20
    ActiveSheet.Range("A2").Value = 30
    ActiveSheet.Range("B2").Value = 40
    Dim v As Variant
    v = ActiveSheet.Range("A1:B2").Value
    Note LBound(v, 1) & ":" & UBound(v, 1) & "x" & LBound(v, 2) & ":" & UBound(v, 2)
    Note v(1, 1) & "," & v(1, 2) & "," & v(2, 1) & "," & v(2, 2)
    Dim out(1 To 2, 1 To 2) As Variant
    out(1, 1) = "x"
    out(1, 2) = "y"
    out(2, 1) = 7
    out(2, 2) = 8
    ActiveSheet.Range("C1:D2").Value = out
    Note ActiveSheet.Range("C1").Value & "|" & ActiveSheet.Range("D2").Value
    RangeValue2DArray = Finish()
End Function

Public Function RangeGeometry() As String
    Dim r As Object
    Set r = ActiveSheet.Range("B2:D5")
    Note CStr(r.Row) & "," & CStr(r.Column)
    Note CStr(r.Count) & "," & CStr(r.Rows.Count) & "," & CStr(r.Columns.Count)
    Note r.Address
    Note r.Address(False, False)
    Note ActiveSheet.Range("C3").Address
    RangeGeometry = Finish()
End Function

Public Function OffsetAndResize() As String
    ActiveSheet.Range("B2").Offset(1, 2).Value = "off"
    Note ActiveSheet.Range("D3").Value
    Dim r As Object
    Set r = ActiveSheet.Range("A1").Resize(2, 3)
    Note r.Address
    r.Value = 7
    Dim r2 As Object
    Set r2 = ActiveSheet.Range("A1:C3").Resize(, 2)
    Note r2.Address
    Dim r3 As Object
    Set r3 = ActiveSheet.Range("A1:C3").Resize(2)
    Note r3.Address
    OffsetAndResize = Finish()
End Function

Public Function OffsetOutOfBounds() As String
    On Error Resume Next
    Dim r As Object
    Set r = ActiveSheet.Range("A1").Offset(-1, 0)
    Note "err=" & CStr(Err.Number)
    Err.Clear
    On Error GoTo 0
    OffsetOutOfBounds = Finish()
End Function

Public Function ClearContentsAndClear() As String
    ActiveSheet.Range("A1").Value = "keepbold"
    ActiveSheet.Range("A1").Font.Bold = True
    ActiveSheet.Range("B1").Value = "clearall"
    ActiveSheet.Range("B1").Font.Bold = True
    ActiveSheet.Range("A1").ClearContents
    ActiveSheet.Range("B1").Clear
    Note "A1=" & CStr(IsEmpty(ActiveSheet.Range("A1").Value)) & ",bold=" & CStr(ActiveSheet.Range("A1").Font.Bold)
    Note "B1=" & CStr(IsEmpty(ActiveSheet.Range("B1").Value)) & ",bold=" & CStr(ActiveSheet.Range("B1").Font.Bold)
    ClearContentsAndClear = Finish()
End Function

Public Function ForEachRangeOrder() As String
    ActiveSheet.Range("A1").Value = 1
    ActiveSheet.Range("B1").Value = 2
    ActiveSheet.Range("A2").Value = 3
    ActiveSheet.Range("B2").Value = 4
    Dim c As Object
    For Each c In ActiveSheet.Range("A1:B2")
        Note c.Address(False, False) & "=" & CStr(c.Value)
    Next c
    ForEachRangeOrder = Finish()
End Function

Public Function WorksheetsAddAndSelect() As String
    Note "init=" & CStr(Worksheets.Count) & "," & Worksheets(1).Name
    Dim ws As Object
    Set ws = Worksheets.Add
    ws.Name = "Data"
    Worksheets("Data").Range("A1").Value = 99
    Note "after=" & CStr(Worksheets.Count) & "," & CStr(Sheets.Count)
    Note "val=" & CStr(Worksheets("Data").Range("A1").Value)
    WorksheetsAddAndSelect = Finish()
End Function

Public Function ActiveSheetAndWorkbookRoots() As String
    Range("A1").Value = "bare"
    Note ActiveSheet.Name
    Note ActiveWorkbook.Worksheets(1).Range("A1").Value
    Note Sheets(1).Range("A1").Value
    ActiveSheetAndWorkbookRoots = Finish()
End Function

Public Function FormulaAndValue() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 20
    ActiveSheet.Range("A3").Value = 30
    ActiveSheet.Range("A4").Formula = "=SUM(A1:A3)"
    ActiveSheet.Range("B1").Formula = "=A1*2+5"
    Note ActiveSheet.Range("A4").Formula & "=" & CStr(ActiveSheet.Range("A4").Value)
    Note ActiveSheet.Range("B1").Formula & "=" & CStr(ActiveSheet.Range("B1").Value)
    FormulaAndValue = Finish()
End Function

Public Function UsedRangeMetrics() As String
    ActiveSheet.Range("B2").Value = "tl"
    ActiveSheet.Range("D4").Value = "br"
    Dim u As Object
    Set u = ActiveSheet.UsedRange
    Note u.Address
    Note CStr(u.Row) & "," & CStr(u.Column) & "," & CStr(u.Rows.Count) & "," & CStr(u.Columns.Count)
    UsedRangeMetrics = Finish()
End Function

Public Function EndDirections() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 20
    ActiveSheet.Range("A3").Value = 30
    ActiveSheet.Range("A4").Value = 40
    ActiveSheet.Range("B1").Value = 50
    ActiveSheet.Range("C1").Value = 60
    Note "down=" & ActiveSheet.Range("A1").End(-4121).Address
    Note "up=" & ActiveSheet.Range("A10").End(-4162).Address
    Note "right=" & ActiveSheet.Range("A1").End(-4161).Address
    Note "left=" & ActiveSheet.Range("E1").End(-4159).Address
    EndDirections = Finish()
End Function

Public Function RangeCopyDestination() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A1").Font.Bold = True
    ActiveSheet.Range("A2").Value = 20
    ActiveSheet.Range("A3").Value = 30
    ActiveSheet.Range("A1:A3").Copy Destination:=ActiveSheet.Range("C1")
    Note CStr(ActiveSheet.Range("C1").Value) & "," & CStr(ActiveSheet.Range("C2").Value) & "," & CStr(ActiveSheet.Range("C3").Value)
    Note "bold=" & CStr(ActiveSheet.Range("C1").Font.Bold) & "," & CStr(ActiveSheet.Range("C2").Font.Bold)
    RangeCopyDestination = Finish()
End Function

Public Function EvaluateAndBracket() As String
    ActiveSheet.Range("A1").Value = 15
    Note CStr(Application.Evaluate("1+2*3"))
    Note CStr([A1].Value)
    Note CStr(ActiveSheet.[A1].Value)
    EvaluateAndBracket = Finish()
End Function

Public Function FontBoldAndNumberFormat() As String
    ActiveSheet.Range("A1").Value = 1234.5
    ActiveSheet.Range("A1").Font.Bold = True
    ActiveSheet.Range("A1").NumberFormat = "0.00"
    Note "bold=" & CStr(ActiveSheet.Range("A1").Font.Bold)
    Note "fmt=" & ActiveSheet.Range("A1").NumberFormat
    FontBoldAndNumberFormat = Finish()
End Function

Public Function RowsAndColumnsIndexing() As String
    ActiveSheet.Rows(2).Cells(1, 3).Value = "r2c3"
    Note CStr(ActiveSheet.Columns(3).Cells(2, 1).Value)
    Note ActiveSheet.Range("B2:D4").Rows(2).Address
    Note ActiveSheet.Range("B2:D4").Columns(2).Address
    RowsAndColumnsIndexing = Finish()
End Function

Public Function CellsRelativeToRange() As String
    Dim c As Object
    Set c = ActiveSheet.Range("B2:D4").Cells(2, 2)
    c.Value = "mid"
    Note c.Address & "=" & CStr(ActiveSheet.Range("C3").Value)
    CellsRelativeToRange = Finish()
End Function

Public Function SheetNameMissingError() As String
    On Error Resume Next
    Dim ws As Object
    Set ws = Worksheets("MissingSheet")
    Note "err=" & CStr(Err.Number)
    Err.Clear
    On Error GoTo 0
    SheetNameMissingError = Finish()
End Function

Public Function CellsZeroIndexError() As String
    On Error Resume Next
    Dim c As Object
    Set c = ActiveSheet.Cells(0, 1)
    Note "err=" & CStr(Err.Number)
    Err.Clear
    On Error GoTo 0
    CellsZeroIndexError = Finish()
End Function

Public Function EmptyCellCoercion() As String
    Dim v As Variant
    v = ActiveSheet.Range("Z9").Value
    Note CStr(IsEmpty(v)) & "," & CStr(VarType(v)) & "," & CStr(v + 5) & ",[" & ("" & v) & "]"
    EmptyCellCoercion = Finish()
End Function

Public Function HasFormulaAndValue2() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Formula = "=A1*3"
    Note "A1=" & CStr(ActiveSheet.Range("A1").HasFormula) & ",v2=" & CStr(ActiveSheet.Range("A1").Value2)
    Note "A2=" & CStr(ActiveSheet.Range("A2").HasFormula) & ",v2=" & CStr(ActiveSheet.Range("A2").Value2)
    Note "A3=" & CStr(ActiveSheet.Range("A3").HasFormula)
    Note "mix=" & CStr(IsNull(ActiveSheet.Range("A1:A2").HasFormula))
    HasFormulaAndValue2 = Finish()
End Function

Public Function EntireRowAndColumn() As String
    Dim er As Object, ec As Object
    Set er = ActiveSheet.Range("B2:C4").EntireRow
    Set ec = ActiveSheet.Range("B2:C4").EntireColumn
    Note "er=" & er.Address & "," & CStr(er.Rows.Count) & "," & CStr(er.Columns.Count)
    Note "ec=" & ec.Address & "," & CStr(ec.Rows.Count) & "," & CStr(ec.Columns.Count)
    EntireRowAndColumn = Finish()
End Function

Public Function CurrentRegionBlock() As String
    ActiveSheet.Range("B2").Value = "h1"
    ActiveSheet.Range("C2").Value = "h2"
    ActiveSheet.Range("B3").Value = 10
    ActiveSheet.Range("C3").Value = 20
    ActiveSheet.Range("D4").Value = 30
    ActiveSheet.Range("F6").Value = "far"
    Note ActiveSheet.Range("B2").CurrentRegion.Address
    Note ActiveSheet.Range("F6").CurrentRegion.Address
    CurrentRegionBlock = Finish()
End Function

Public Function WorksheetFunctionAggregates() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 20
    ActiveSheet.Range("A3").Value = 30
    ActiveSheet.Range("A4").Value = "label"
    Dim wf As Object
    Set wf = Application.WorksheetFunction
    Note "sum=" & CStr(wf.Sum(ActiveSheet.Range("A1:A4")))
    Note "avg=" & CStr(wf.Average(ActiveSheet.Range("A1:A4")))
    Note "min=" & CStr(wf.Min(ActiveSheet.Range("A1:A4")))
    Note "max=" & CStr(wf.Max(ActiveSheet.Range("A1:A4")))
    Note "cnt=" & CStr(wf.Count(ActiveSheet.Range("A1:A4")))
    Note "cnta=" & CStr(wf.CountA(ActiveSheet.Range("A1:A4")))
    WorksheetFunctionAggregates = Finish()
End Function

Public Function IntersectRanges() As String
    Dim hit As Object, miss As Object
    Set hit = Application.Intersect(ActiveSheet.Range("A1:C3"), ActiveSheet.Range("B2:D4"))
    Set miss = Application.Intersect(ActiveSheet.Range("A1:B2"), ActiveSheet.Range("D4:E5"))
    Note "hit=" & hit.Address
    Note "miss=" & CStr(miss Is Nothing)
    IntersectRanges = Finish()
End Function

Public Function RangeFindWholeAndPart() As String
    ActiveSheet.Range("A1").Value = "Alpha"
    ActiveSheet.Range("B1").Value = "Alphabet"
    ActiveSheet.Range("A2").Value = "Beta"
    Dim f1 As Object, f2 As Object, f3 As Object
    Set f1 = ActiveSheet.Range("A1:B2").Find(What:="bet", LookAt:=2, MatchCase:=False)
    Set f2 = ActiveSheet.Range("A1:B2").Find(What:="beta", LookAt:=1, MatchCase:=False)
    Set f3 = ActiveSheet.Range("A1:B2").Find(What:="gamma", LookAt:=2, MatchCase:=False)
    Note "f1=" & f1.Address
    Note "f2=" & f2.Address
    Note "f3=" & CStr(f3 Is Nothing)
    RangeFindWholeAndPart = Finish()
End Function

Public Function RangeWorksheetAndIndex() As String
    Dim ws2 As Object
    Set ws2 = Worksheets.Add
    ws2.Name = "Summary"
    Note "rws=" & ws2.Range("C5").Worksheet.Name & "," & ws2.Range("C5").Parent.Name
    Note "idx=" & CStr(Worksheets("Sheet1").Index) & "," & CStr(ws2.Index)
    RangeWorksheetAndIndex = Finish()
End Function

Public Function FontStyleAndInteriorColor() As String
    Dim r As Object
    Set r = ActiveSheet.Range("A1")
    r.Font.Italic = True
    r.Font.Size = 14
    r.Interior.Color = RGB(255, 255, 0)
    Note "it=" & CStr(r.Font.Italic) & ",sz=" & CStr(r.Font.Size) & ",bg=" & CStr(r.Interior.Color)
    FontStyleAndInteriorColor = Finish()
End Function

Public Function ApplicationSettingsRoundtrip() As String
    Dim su0 As Boolean, da0 As Boolean, ee0 As Boolean, calc0 As Long
    su0 = Application.ScreenUpdating
    da0 = Application.DisplayAlerts
    ee0 = Application.EnableEvents
    calc0 = Application.Calculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = -4135
    Note "off=" & CStr(Application.ScreenUpdating) & "," & CStr(Application.DisplayAlerts) & "," & CStr(Application.EnableEvents) & "," & CStr(Application.Calculation)
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.Calculation = -4105
    Note "on=" & CStr(Application.ScreenUpdating) & "," & CStr(Application.DisplayAlerts) & "," & CStr(Application.EnableEvents) & "," & CStr(Application.Calculation)
    Application.ScreenUpdating = su0
    Application.DisplayAlerts = da0
    Application.EnableEvents = ee0
    Application.Calculation = calc0
    ApplicationSettingsRoundtrip = Finish()
End Function

Public Function WorksheetFunctionMatchIndex() As String
    ActiveSheet.Range("A1").Value = "Red"
    ActiveSheet.Range("A2").Value = "Green"
    ActiveSheet.Range("A3").Value = "Blue"
    ActiveSheet.Range("B1").Value = 100
    ActiveSheet.Range("B2").Value = 200
    ActiveSheet.Range("B3").Value = 300
    Dim wf As Object
    Set wf = Application.WorksheetFunction
    Note "m=" & CStr(wf.Match("green", ActiveSheet.Range("A1:A3"), 0))
    Note "idx=" & CStr(wf.Index(ActiveSheet.Range("A1:B3"), 2, 2))
    Dim missErr As Long
    On Error Resume Next
    Dim x As Variant: x = wf.Match("yellow", ActiveSheet.Range("A1:A3"), 0)
    missErr = Err.Number
    On Error GoTo 0
    Note "miss=" & CStr(missErr)
    WorksheetFunctionMatchIndex = Finish()
End Function

Public Function WorksheetFunctionVLookup() As String
    ActiveSheet.Range("A1").Value = "k1": ActiveSheet.Range("B1").Value = 11
    ActiveSheet.Range("A2").Value = "k2": ActiveSheet.Range("B2").Value = 22
    ActiveSheet.Range("A3").Value = "k3": ActiveSheet.Range("B3").Value = 33
    Dim wf As Object
    Set wf = Application.WorksheetFunction
    Note "hit=" & CStr(wf.VLookup("K2", ActiveSheet.Range("A1:B3"), 2, False))
    Dim e1 As Long, e2 As Long
    On Error Resume Next
    Err.Clear: Dim v1 As Variant: v1 = wf.VLookup("k9", ActiveSheet.Range("A1:B3"), 2, False): e1 = Err.Number
    Err.Clear: Dim v2 As Variant: v2 = wf.VLookup("k1", ActiveSheet.Range("A1:B3"), 5, False): e2 = Err.Number
    On Error GoTo 0
    Note "errs=" & CStr(e1) & "," & CStr(e2)
    WorksheetFunctionVLookup = Finish()
End Function

Public Function WorksheetFunctionCountIfSumIf() As String
    ActiveSheet.Range("A1").Value = "apple": ActiveSheet.Range("B1").Value = 10
    ActiveSheet.Range("A2").Value = "apricot": ActiveSheet.Range("B2").Value = 25
    ActiveSheet.Range("A3").Value = "banana": ActiveSheet.Range("B3").Value = 40
    Dim wf As Object
    Set wf = Application.WorksheetFunction
    Note "c_wild=" & CStr(wf.CountIf(ActiveSheet.Range("A1:A3"), "ap*"))
    Note "c_gt=" & CStr(wf.CountIf(ActiveSheet.Range("B1:B3"), ">15"))
    Note "s_wild=" & CStr(wf.SumIf(ActiveSheet.Range("A1:A3"), "ap*", ActiveSheet.Range("B1:B3")))
    Note "s_gt=" & CStr(wf.SumIf(ActiveSheet.Range("B1:B3"), ">=25"))
    WorksheetFunctionCountIfSumIf = Finish()
End Function

Public Function RangeFindAfterWrap() As String
    ActiveSheet.Range("A1").Value = "dup"
    ActiveSheet.Range("B1").Value = "other"
    ActiveSheet.Range("A2").Value = "dup"
    Dim f1 As Object, f2 As Object
    Set f1 = ActiveSheet.Range("A1:B2").Find(What:="dup", LookAt:=1)
    Set f2 = ActiveSheet.Range("A1:B2").Find(What:="dup", After:=ActiveSheet.Range("A2"), LookAt:=1)
    Note "f1=" & f1.Address
    Note "f2=" & f2.Address
    RangeFindAfterWrap = Finish()
End Function

Public Function RangeCountOverflowAndCountLarge() As String
    Dim e As Long
    On Error Resume Next
    Dim c As Long: c = ActiveSheet.Cells.Count
    e = Err.Number
    On Error GoTo 0
    Note "err=" & CStr(e)
    Note "large=" & CStr(ActiveSheet.Cells.CountLarge)
    RangeCountOverflowAndCountLarge = Finish()
End Function

Public Function RangeTextAndMergeArea() As String
    ActiveSheet.Range("B2").Value = "Header"
    ActiveSheet.Range("B2:D3").Merge
    Note "txt=" & ActiveSheet.Range("B2").Text
    Note "mc=" & CStr(ActiveSheet.Range("C3").MergeCells)
    Note "area=" & ActiveSheet.Range("C3").MergeArea.Address
    ActiveSheet.Range("B2:D3").UnMerge
    Note "after=" & CStr(ActiveSheet.Range("C3").MergeCells)
    RangeTextAndMergeArea = Finish()
End Function

Public Function WorksheetFunctionArraysAndErrors() As String
    Dim wf As Object
    Set wf = Application.WorksheetFunction
    Note "arr=" & CStr(wf.Sum(Array(1, 2, 3), "4"))
    ActiveSheet.Range("A1").Value = CVErr(2042)
    Dim e As Long
    On Error Resume Next
    Dim x As Variant: x = wf.Sum(ActiveSheet.Range("A1"))
    e = Err.Number
    On Error GoTo 0
    Note "err=" & CStr(e)
    WorksheetFunctionArraysAndErrors = Finish()
End Function

Public Function RangeReplaceAndClearFormats() As String
    ActiveSheet.Range("A1").Value = "foo bar foo"
    ActiveSheet.Range("A2").Value = "FOO"
    ActiveSheet.Range("A1").Font.Bold = True
    ActiveSheet.Range("A1").Font.Italic = True
    ActiveSheet.Range("A1").NumberFormat = "0.00"
    Dim ok1 As Boolean, ok2 As Boolean
    ok1 = ActiveSheet.Range("A1:A2").Replace(What:="foo", Replacement:="baz", LookAt:=2, MatchCase:=True)
    ok2 = ActiveSheet.Range("A1:A2").Replace(What:="foo", Replacement:="QUX", LookAt:=1, MatchCase:=False)
    ActiveSheet.Range("A1").ClearFormats
    Note "ok=" & CStr(ok1) & "," & CStr(ok2)
    Note "v=" & ActiveSheet.Range("A1").Value & "|" & ActiveSheet.Range("A2").Value
    Note "fmt=" & CStr(ActiveSheet.Range("A1").Font.Bold) & "," & CStr(ActiveSheet.Range("A1").Font.Italic) & "," & ActiveSheet.Range("A1").NumberFormat
    RangeReplaceAndClearFormats = Finish()
End Function

Public Function WorksheetVisibleAndDelete() As String
    Dim ws2 As Object, ws3 As Object
    Set ws2 = Worksheets.Add(After:=Worksheets("Sheet1"))
    ws2.Name = "Mid"
    Set ws3 = Worksheets.Add(Before:=ws2)
    ws3.Name = "Early"
    Note "order=" & Worksheets(1).Name & "," & Worksheets(2).Name & "," & Worksheets(3).Name
    ws3.Visible = 0
    ws2.Visible = 2
    Note "vis=" & CStr(Worksheets("Sheet1").Visible) & "," & CStr(ws3.Visible) & "," & CStr(ws2.Visible)
    ws3.Delete
    Note "after_del=" & CStr(Worksheets.Count) & "," & Worksheets(1).Name & "," & Worksheets(2).Name
    WorksheetVisibleAndDelete = Finish()
End Function

Public Function WorksheetFunctionRoundAndOrderStats() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 40
    ActiveSheet.Range("A3").Value = 20
    ActiveSheet.Range("A4").Value = 30
    Dim wf As Object
    Set wf = Application.WorksheetFunction
    Note "rnd=" & CStr(wf.Round(2.5, 0)) & "," & CStr(wf.Round(-2.5, 0)) & "," & CStr(wf.Round(1234, -2))
    Note "ud=" & CStr(wf.RoundUp(2.1, 0)) & "," & CStr(wf.RoundUp(-2.1, 0)) & "," & CStr(wf.RoundDown(2.9, 0)) & "," & CStr(wf.RoundDown(-2.9, 0))
    Note "ord=" & CStr(wf.Median(ActiveSheet.Range("A1:A4"))) & "," & CStr(wf.Large(ActiveSheet.Range("A1:A4"), 2)) & "," & CStr(wf.Small(ActiveSheet.Range("A1:A4"), 2))
    WorksheetFunctionRoundAndOrderStats = Finish()
End Function

Public Function WorksheetFunctionSumProductAndCountBlank() As String
    ActiveSheet.Range("A1").Value = 2: ActiveSheet.Range("B1").Value = 10
    ActiveSheet.Range("A2").Value = 3: ActiveSheet.Range("B2").Value = 20
    ActiveSheet.Range("A3").Value = 4: ActiveSheet.Range("B3").Value = 30
    ActiveSheet.Range("C1").Value = "x"
    ActiveSheet.Range("C3").Value = ""
    Dim wf As Object
    Set wf = Application.WorksheetFunction
    Note "sp=" & CStr(wf.SumProduct(ActiveSheet.Range("A1:A3"), ActiveSheet.Range("B1:B3")))
    Note "cb=" & CStr(wf.CountBlank(ActiveSheet.Range("C1:C4")))
    WorksheetFunctionSumProductAndCountBlank = Finish()
End Function

Public Function RangeFontColorNameAndUnderline() As String
    Dim r As Object
    Set r = ActiveSheet.Range("B2")
    r.Value = "styled"
    r.Font.Color = RGB(0, 128, 255)
    r.Font.Name = "Arial"
    r.Font.Underline = 2
    Note "f=" & CStr(r.Font.Color) & "," & r.Font.Name & "," & CStr(r.Font.Underline)
    r.Font.Underline = False
    Note "ul_off=" & CStr(r.Font.Underline)
    RangeFontColorNameAndUnderline = Finish()
End Function

Public Function RangeRowsAndColumnsIteration() As String
    Dim r As Object, c As Object
    Dim rAddrs As String, cAddrs As String
    For Each r In ActiveSheet.Range("B2:D4").Rows
        rAddrs = rAddrs & r.Address(False, False) & ";"
    Next r
    For Each c In ActiveSheet.Range("B2:D4").Columns
        cAddrs = cAddrs & c.Address(False, False) & ";"
    Next c
    Note "rows=" & rAddrs
    Note "cols=" & cAddrs
    RangeRowsAndColumnsIteration = Finish()
End Function

Public Function RangeAddressRelativeAndMixed() As String
    Dim r As Object
    Set r = ActiveSheet.Range("B2:C4")
    Note "a1=" & r.Address(True, True)
    Note "a2=" & r.Address(False, False)
    Note "a3=" & r.Address(True, False)
    Note "a4=" & r.Address(False, True)
    RangeAddressRelativeAndMixed = Finish()
End Function

Public Function CrossSheetCopyAndNamedIndex() As String
    Dim ws2 As Object
    Set ws2 = Worksheets.Add(After:=Worksheets("Sheet1"))
    ws2.Name = "Dest"
    Worksheets("Sheet1").Range("A1").Value = "src"
    Worksheets("Sheet1").Range("A1").Font.Bold = True
    Worksheets("Sheet1").Range("A1").Copy Destination:=ws2.Range("C3")
    Note "dest=" & ws2.Range("C3").Value & "," & CStr(ws2.Range("C3").Font.Bold)
    Note "cnt=" & CStr(Worksheets.Count) & "," & Worksheets(2).Name
    CrossSheetCopyAndNamedIndex = Finish()
End Function

Public Function WorksheetFunctionCountIfsSumIfs() As String
    ActiveSheet.Range("A1").Value = "East": ActiveSheet.Range("B1").Value = "A": ActiveSheet.Range("C1").Value = 10
    ActiveSheet.Range("A2").Value = "East": ActiveSheet.Range("B2").Value = "B": ActiveSheet.Range("C2").Value = 20
    ActiveSheet.Range("A3").Value = "West": ActiveSheet.Range("B3").Value = "A": ActiveSheet.Range("C3").Value = 30
    ActiveSheet.Range("A4").Value = "East": ActiveSheet.Range("B4").Value = "A": ActiveSheet.Range("C4").Value = 40
    Dim wf As Object
    Set wf = Application.WorksheetFunction
    Note "ci=" & CStr(wf.CountIfs(ActiveSheet.Range("A1:A4"), "east", ActiveSheet.Range("B1:B4"), "a"))
    Note "si=" & CStr(wf.SumIfs(ActiveSheet.Range("C1:C4"), ActiveSheet.Range("A1:A4"), "east", ActiveSheet.Range("B1:B4"), "a"))
    WorksheetFunctionCountIfsSumIfs = Finish()
End Function

Public Function WorksheetFunctionAverageIfAndIfs() As String
    ActiveSheet.Range("A1").Value = "x": ActiveSheet.Range("B1").Value = 10: ActiveSheet.Range("C1").Value = 1
    ActiveSheet.Range("A2").Value = "x": ActiveSheet.Range("B2").Value = 30: ActiveSheet.Range("C2").Value = 2
    ActiveSheet.Range("A3").Value = "y": ActiveSheet.Range("B3").Value = 50: ActiveSheet.Range("C3").Value = 2
    Dim wf As Object
    Set wf = Application.WorksheetFunction
    Note "ai=" & CStr(wf.AverageIf(ActiveSheet.Range("A1:A3"), "x", ActiveSheet.Range("B1:B3")))
    Note "ais=" & CStr(wf.AverageIfs(ActiveSheet.Range("B1:B3"), ActiveSheet.Range("A1:A3"), "x", ActiveSheet.Range("C1:C3"), ">1"))
    Dim e As Long
    On Error Resume Next
    Dim z As Variant: z = wf.AverageIf(ActiveSheet.Range("A1:A3"), "none", ActiveSheet.Range("B1:B3"))
    e = Err.Number
    On Error GoTo 0
    Note "err=" & CStr(e)
    WorksheetFunctionAverageIfAndIfs = Finish()
End Function

Public Function WorksheetFunctionTransposeRange() As String
    ActiveSheet.Range("A1").Value = 1: ActiveSheet.Range("B1").Value = 2
    ActiveSheet.Range("A2").Value = 3: ActiveSheet.Range("B2").Value = 4
    ActiveSheet.Range("A3").Value = 5: ActiveSheet.Range("B3").Value = 6
    Dim t As Variant, t2 As Variant
    t = Application.WorksheetFunction.Transpose(ActiveSheet.Range("A1:B3"))
    Note "dims=" & LBound(t, 1) & ":" & UBound(t, 1) & "x" & LBound(t, 2) & ":" & UBound(t, 2)
    Note "vals=" & t(1, 1) & "," & t(1, 2) & "," & t(1, 3) & ";" & t(2, 1) & "," & t(2, 2) & "," & t(2, 3)
    t2 = Application.WorksheetFunction.Transpose(t)
    Note "back=" & LBound(t2, 1) & ":" & UBound(t2, 1) & "x" & LBound(t2, 2) & ":" & UBound(t2, 2) & "=" & t2(3, 2)
    WorksheetFunctionTransposeRange = Finish()
End Function

Public Function RangeHiddenRowsAndColumns() As String
    ActiveSheet.Rows(2).Hidden = True
    ActiveSheet.Columns("C").Hidden = True
    Note "r=" & CStr(ActiveSheet.Rows(1).Hidden) & "," & CStr(ActiveSheet.Rows(2).Hidden)
    Note "c=" & CStr(ActiveSheet.Columns("B").Hidden) & "," & CStr(ActiveSheet.Columns("C").Hidden)
    ActiveSheet.Rows(2).Hidden = False
    ActiveSheet.Columns("C").Hidden = False
    Note "after=" & CStr(ActiveSheet.Rows(2).Hidden) & "," & CStr(ActiveSheet.Columns("C").Hidden)
    RangeHiddenRowsAndColumns = Finish()
End Function

Public Function RangeWholeRowAndColumnRefs() As String
    Note "r=" & CStr(ActiveSheet.Range("2:4").Rows.Count) & "," & CStr(ActiveSheet.Range("2:4").Columns.Count)
    Note "c=" & CStr(ActiveSheet.Range("B:D").Rows.Count) & "," & CStr(ActiveSheet.Range("B:D").Columns.Count)
    Note "rc=" & CStr(ActiveSheet.Range("2:4").Row) & "," & CStr(ActiveSheet.Range("B:D").Column)
    RangeWholeRowAndColumnRefs = Finish()
End Function

Public Function ApplicationMatchErrorValueVsThrow() As String
    ActiveSheet.Range("A1").Value = "alpha"
    ActiveSheet.Range("A2").Value = "beta"
    Dim hit As Variant, miss As Variant
    hit = Application.Match("beta", ActiveSheet.Range("A1:A2"), 0)
    miss = Application.Match("gamma", ActiveSheet.Range("A1:A2"), 0)
    Note "hit=" & CStr(hit) & ",miss_err=" & CStr(IsError(miss)) & ",vt=" & CStr(VarType(miss)) & ",str=" & CStr(miss)
    Dim e As Long
    On Error Resume Next
    Dim x As Variant: x = Application.WorksheetFunction.Match("gamma", ActiveSheet.Range("A1:A2"), 0)
    e = Err.Number
    On Error GoTo 0
    Note "wsf_err=" & CStr(e)
    ApplicationMatchErrorValueVsThrow = Finish()
End Function

Public Function RowAndColumnInsertDelete() As String
    ActiveSheet.Range("A1").Value = "r1a": ActiveSheet.Range("B1").Value = "r1b"
    ActiveSheet.Range("A2").Value = "r2a": ActiveSheet.Range("B2").Value = "r2b"
    ActiveSheet.Range("A3").Value = "r3a": ActiveSheet.Range("B3").Value = "r3b"
    ActiveSheet.Rows(2).Insert
    Note "insR=" & CStr(IsEmpty(ActiveSheet.Range("A2").Value)) & "," & ActiveSheet.Range("A3").Value & "," & ActiveSheet.Range("A4").Value
    ActiveSheet.Rows(3).Delete
    Note "delR=" & ActiveSheet.Range("A1").Value & "," & CStr(IsEmpty(ActiveSheet.Range("A2").Value)) & "," & ActiveSheet.Range("A3").Value
    ActiveSheet.Columns("B").Insert
    Note "insC=" & ActiveSheet.Range("A1").Value & "," & CStr(IsEmpty(ActiveSheet.Range("B1").Value)) & "," & ActiveSheet.Range("C1").Value
    ActiveSheet.Columns("B").Delete
    Note "delC=" & ActiveSheet.Range("A1").Value & "," & ActiveSheet.Range("B1").Value & "," & ActiveSheet.Range("B3").Value
    RowAndColumnInsertDelete = Finish()
End Function

Public Function WorksheetFunctionHLookupAndRank() As String
    ActiveSheet.Range("A1").Value = 10: ActiveSheet.Range("B1").Value = 20: ActiveSheet.Range("C1").Value = 30
    ActiveSheet.Range("A2").Value = "low": ActiveSheet.Range("B2").Value = "mid": ActiveSheet.Range("C2").Value = "high"
    Note "hl_exact=" & Application.WorksheetFunction.HLookup(20, ActiveSheet.Range("A1:C2"), 2, False)
    Note "hl_approx=" & Application.WorksheetFunction.HLookup(25, ActiveSheet.Range("A1:C2"), 2, True)
    Dim missErr As Long
    On Error Resume Next
    Dim bad As Variant: bad = Application.WorksheetFunction.HLookup(99, ActiveSheet.Range("A1:C2"), 2, False)
    missErr = Err.Number
    Err.Clear
    On Error GoTo 0
    Note "hl_err=" & CStr(missErr)
    ActiveSheet.Range("E1").Value = 50: ActiveSheet.Range("E2").Value = 20: ActiveSheet.Range("E3").Value = 50: ActiveSheet.Range("E4").Value = 10
    Note "rk_desc=" & CStr(Application.WorksheetFunction.Rank(50, ActiveSheet.Range("E1:E4"), 0)) & "," & CStr(Application.WorksheetFunction.Rank(20, ActiveSheet.Range("E1:E4"), 0))
    Note "rk_asc=" & CStr(Application.WorksheetFunction.Rank(10, ActiveSheet.Range("E1:E4"), 1)) & "," & CStr(Application.WorksheetFunction.Rank(50, ActiveSheet.Range("E1:E4"), 1))
    WorksheetFunctionHLookupAndRank = Finish()
End Function

Public Function WorksheetFunctionTextHelpers() As String
    Note "proper=" & Application.WorksheetFunction.Proper("hELLo wORld-vba")
    Note "clean=" & Application.WorksheetFunction.Clean("ab" & Chr$(7) & "cd" & Chr$(10) & "ef")
    Note "trim=[" & Application.WorksheetFunction.Trim("   foo   bar   baz  ") & "]"
    Note "rept=" & Application.WorksheetFunction.Rept("ab", 3)
    Note "sub_all=" & Application.WorksheetFunction.Substitute("a-b-a-c-a", "a", "X")
    Note "sub_2=" & Application.WorksheetFunction.Substitute("a-b-a-c-a", "a", "X", 2)
    WorksheetFunctionTextHelpers = Finish()
End Function

Public Function RangeAlignmentAndWrapText() As String
    ActiveSheet.Range("A1").WrapText = True
    ActiveSheet.Range("A1").HorizontalAlignment = -4108
    ActiveSheet.Range("A1").VerticalAlignment = -4160
    ActiveSheet.Range("A2").WrapText = False
    ActiveSheet.Range("A2").HorizontalAlignment = -4152
    ActiveSheet.Range("A2").VerticalAlignment = -4108
    Note "a1=" & CStr(ActiveSheet.Range("A1").WrapText) & "," & CStr(ActiveSheet.Range("A1").HorizontalAlignment) & "," & CStr(ActiveSheet.Range("A1").VerticalAlignment)
    Note "mix=" & CStr(IsNull(ActiveSheet.Range("A1:A2").WrapText)) & "," & CStr(IsNull(ActiveSheet.Range("A1:A2").HorizontalAlignment)) & "," & CStr(IsNull(ActiveSheet.Range("A1:A2").VerticalAlignment))
    ActiveSheet.Range("A1").ClearFormats
    Note "clr=" & CStr(ActiveSheet.Range("A1").WrapText) & "," & CStr(ActiveSheet.Range("A1").HorizontalAlignment) & "," & CStr(ActiveSheet.Range("A1").VerticalAlignment)
    RangeAlignmentAndWrapText = Finish()
End Function

Public Function RangeRowHeightAndColWidth() As String
    ActiveSheet.Rows(2).RowHeight = 24
    ActiveSheet.Rows(3).RowHeight = 30
    ActiveSheet.Columns("B").ColumnWidth = 15
    ActiveSheet.Columns("C").ColumnWidth = 20
    Note "rh=" & CStr(ActiveSheet.Rows(2).RowHeight) & "," & CStr(ActiveSheet.Rows(3).RowHeight) & ",mix=" & CStr(IsNull(ActiveSheet.Range("A2:A3").RowHeight))
    Note "cw=" & CStr(ActiveSheet.Columns("B").ColumnWidth) & "," & CStr(ActiveSheet.Columns("C").ColumnWidth) & ",mix=" & CStr(IsNull(ActiveSheet.Range("B1:C1").ColumnWidth))
    RangeRowHeightAndColWidth = Finish()
End Function

Public Function WorksheetFunctionMathExact() As String
    ActiveSheet.Range("A1").Value = 2: ActiveSheet.Range("A2").Value = 3: ActiveSheet.Range("A3").Value = 5
    Note "prod=" & CStr(Application.WorksheetFunction.Product(ActiveSheet.Range("A1:A3")))
    Note "pow=" & CStr(Application.WorksheetFunction.Power(2, 10))
    Note "fact=" & CStr(Application.WorksheetFunction.Fact(6))
    Note "gcd=" & CStr(Application.WorksheetFunction.Gcd(24, 36, 60))
    Note "lcm=" & CStr(Application.WorksheetFunction.Lcm(4, 6, 15))
    Note "comb=" & CStr(Application.WorksheetFunction.Combin(8, 3))
    WorksheetFunctionMathExact = Finish()
End Function

Public Function WorksheetFunctionRangeLookupArgs() As String
    ActiveSheet.Range("A1").Value = "alpha": ActiveSheet.Range("C1").Value = 10
    ActiveSheet.Range("A2").Value = "beta": ActiveSheet.Range("C2").Value = 20
    ActiveSheet.Range("A3").Value = "gamma": ActiveSheet.Range("C3").Value = 30
    ActiveSheet.Range("B1").Value = "beta"
    ActiveSheet.Range("D1").Value = 20
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note "m=" & CStr(Application.Match(ActiveSheet.Range("B1"), ActiveSheet.Range("A1:A3"), 0))
    Note "vl=" & CStr(Application.VLookup(ActiveSheet.Range("B1"), ActiveSheet.Range("A1:C3"), 3, False))
    Note "ci=" & CStr(wf.CountIf(ActiveSheet.Range("A1:A3"), ActiveSheet.Range("B1")))
    Note "si=" & CStr(wf.SumIf(ActiveSheet.Range("A1:A3"), ActiveSheet.Range("B1"), ActiveSheet.Range("C1:C3")))
    Note "rk=" & CStr(wf.Rank(ActiveSheet.Range("D1"), ActiveSheet.Range("C1:C3"), 0))
    WorksheetFunctionRangeLookupArgs = Finish()
End Function

Public Function WorksheetFunctionCountIfBlanks() As String
    ActiveSheet.Range("A1").Value = 5: ActiveSheet.Range("B1").Value = 100
    ActiveSheet.Range("A2").Value = 10: ActiveSheet.Range("B2").Value = 200
    ' A3 and A4 remain blank; B3=300, B4=400
    ActiveSheet.Range("B3").Value = 300: ActiveSheet.Range("B4").Value = 400
    ActiveSheet.Range("A5").Value = "": ActiveSheet.Range("B5").Value = 500
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note "ne5=" & CStr(wf.CountIf(ActiveSheet.Range("A1:A5"), "<>5"))
    Note "emp=" & CStr(wf.CountIf(ActiveSheet.Range("A1:A5"), ""))
    Note "eq=" & CStr(wf.CountIf(ActiveSheet.Range("A1:A5"), "="))
    Note "ne=" & CStr(wf.CountIf(ActiveSheet.Range("A1:A5"), "<>"))
    Note "si_emp=" & CStr(wf.SumIf(ActiveSheet.Range("A1:A5"), "", ActiveSheet.Range("B1:B5")))
    Note "ai_emp=" & CStr(wf.AverageIf(ActiveSheet.Range("A1:A5"), "", ActiveSheet.Range("B1:B5")))
    Note "cis=" & CStr(wf.CountIfs(ActiveSheet.Range("A1:A5"), "", ActiveSheet.Range("B1:B5"), ">=400"))
    WorksheetFunctionCountIfBlanks = Finish()
End Function

Public Function WorksheetFunctionLookupWildcards() As String
    ActiveSheet.Range("A1").Value = "alpha": ActiveSheet.Range("B1").Value = 10
    ActiveSheet.Range("A2").Value = "beta": ActiveSheet.Range("B2").Value = 20
    ActiveSheet.Range("A3").Value = "hello world": ActiveSheet.Range("B3").Value = 30
    ActiveSheet.Range("A4").Value = "a*b": ActiveSheet.Range("B4").Value = 40
    ActiveSheet.Range("D1").Value = "x-mid-y": ActiveSheet.Range("D2").Value = 99
    Note "m_star=" & CStr(Application.Match("he*", ActiveSheet.Range("A1:A4"), 0))
    Note "m_q=" & CStr(Application.Match("b?ta", ActiveSheet.Range("A1:A4"), 0))
    Note "m_esc=" & CStr(Application.Match("a~*b", ActiveSheet.Range("A1:A4"), 0))
    Note "vl_star=" & CStr(Application.VLookup("he*", ActiveSheet.Range("A1:B4"), 2, False))
    Note "hl_star=" & CStr(Application.WorksheetFunction.HLookup("*mid*", ActiveSheet.Range("D1:D2"), 2, False))
    WorksheetFunctionLookupWildcards = Finish()
End Function

Public Function WorksheetFunctionRoundDecimalExact() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note "r1=" & CStr(wf.Round(1.005, 2)) & "," & CStr(wf.Round(2.675, 2)) & "," & CStr(wf.Round(-1.005, 2)) & "," & CStr(wf.Round(0.145, 2))
    Note "r2=" & CStr(wf.RoundUp(1.005, 2)) & "," & CStr(wf.RoundDown(1.005, 2)) & "," & CStr(wf.Round(1234.5, -2))
    Note "r3=" & CStr(wf.RoundUp(0.1 + 0.2, 1)) & "," & CStr(wf.Round(9.995, 2))
    WorksheetFunctionRoundDecimalExact = Finish()
End Function

Public Function RangeReplaceTypedAndUnicode() As String
    ActiveSheet.Range("A1").Value = 12.5
    ActiveSheet.Range("A1").Replace What:="5", Replacement:="6", LookAt:=2
    ActiveSheet.Range("A2").Value = "12.5"
    ActiveSheet.Range("A2").Replace What:="5", Replacement:="6", LookAt:=2
    ActiveSheet.Range("A3").Value = "foo"
    ActiveSheet.Range("A3").Replace What:="foo", Replacement:="true", LookAt:=2
    ActiveSheet.Range("A4").Value = "caf" & ChrW(233) & " x"
    ActiveSheet.Range("A4").Replace What:="x", Replacement:="y", LookAt:=2
    Dim subRes As String
    subRes = Application.WorksheetFunction.Substitute("caf" & ChrW(233) & " x", "x", "y")
    Note "num=" & TypeName(ActiveSheet.Range("A1").Value) & ":" & CStr(ActiveSheet.Range("A1").Value)
    Note "str=" & TypeName(ActiveSheet.Range("A2").Value) & ":" & CStr(ActiveSheet.Range("A2").Value)
    Note "boo=" & TypeName(ActiveSheet.Range("A3").Value) & ":" & CStr(ActiveSheet.Range("A3").Value)
    Note "uni=" & CStr(Len(ActiveSheet.Range("A4").Value)) & ":" & CStr(AscW(Mid$(ActiveSheet.Range("A4").Value, 4, 1))) & ":" & Right$(ActiveSheet.Range("A4").Value, 1)
    Note "sub=" & CStr(Len(subRes)) & ":" & CStr(AscW(Mid$(subRes, 4, 1))) & ":" & Right$(subRes, 1)
    RangeReplaceTypedAndUnicode = Finish()
End Function

Public Function WorksheetCopyAndInsertDimensions() As String
    ActiveSheet.Rows(2).RowHeight = 33
    ActiveSheet.Columns("B").ColumnWidth = 22
    ActiveSheet.Copy After:=ActiveSheet
    Dim ws2 As Object: Set ws2 = Worksheets(2)
    Note "copy=" & CStr(ws2.Rows(2).RowHeight) & "," & CStr(ws2.Columns("B").ColumnWidth)
    ActiveSheet.Rows(2).Insert
    ActiveSheet.Columns("B").Insert
    Note "shift=" & CStr(ActiveSheet.Rows(3).RowHeight) & "," & CStr(ActiveSheet.Columns("C").ColumnWidth)
    WorksheetCopyAndInsertDimensions = Finish()
End Function

Public Function WorksheetFunctionTransposeShapes() As String
    ActiveSheet.Range("A1").Value = 7: ActiveSheet.Range("B1").Value = 8
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim tr As Variant: tr = wf.Transpose(ActiveSheet.Range("A1:B1"))
    Note "row=" & CStr(LBound(tr, 1)) & ":" & CStr(UBound(tr, 1)) & "x" & CStr(LBound(tr, 2)) & ":" & CStr(UBound(tr, 2)) & "=" & CStr(tr(1, 1)) & "," & CStr(tr(2, 1))
    Dim ta As Variant: ta = wf.Transpose(Array(10, 20, 30))
    Note "arr=" & CStr(LBound(ta, 1)) & ":" & CStr(UBound(ta, 1)) & "x" & CStr(LBound(ta, 2)) & ":" & CStr(UBound(ta, 2)) & "=" & CStr(ta(1, 1)) & "," & CStr(ta(3, 1))
    Note "one=" & CStr(wf.Transpose(ActiveSheet.Range("A1")))
    WorksheetFunctionTransposeShapes = Finish()
End Function

Public Function WorksheetFunctionOverflowAndBounds() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim eLcm As Long, eComb As Long, eOff As Long, eRes As Long
    On Error Resume Next
    Dim z As Variant
    z = wf.Lcm(9007199254740881#, 9007199254740847#)
    eLcm = Err.Number: Err.Clear
    z = wf.Combin(1E+15, 5E+14)
    eComb = Err.Number: Err.Clear
    Dim r As Object
    Set r = ActiveSheet.Range("A1").Offset(2147483647, 0)
    eOff = Err.Number: Err.Clear
    Set r = ActiveSheet.Range("B2").Resize(2147483647, 1)
    eRes = Err.Number: Err.Clear
    On Error GoTo 0
    Note "rnd=" & CStr(wf.Round(1.5, -2147483648#))
    Note "errs=" & CStr(eLcm) & "," & CStr(eComb) & "," & CStr(eOff) & "," & CStr(eRes)
    WorksheetFunctionOverflowAndBounds = Finish()
End Function

Public Function RangeSpecialCellsLastCell() As String
    Note "empty=" & ActiveSheet.Cells.SpecialCells(11).Address(False, False)
    ActiveSheet.Range("C4").Value = 10
    ActiveSheet.Range("B2").Value = 20
    Note "filled=" & ActiveSheet.Cells.SpecialCells(11).Address(False, False)
    RangeSpecialCellsLastCell = Finish()
End Function

Public Function RangeCopyClipboardAndPasteSpecial() As String
    ActiveSheet.Range("A1").Value = "hi"
    ActiveSheet.Range("A1").Font.Bold = True
    ActiveSheet.Range("A1").Copy
    Note "ccm1=" & CStr(Application.CutCopyMode)
    ActiveSheet.Range("D1").PasteSpecial Paste:=-4163
    ActiveSheet.Range("D2").PasteSpecial Paste:=-4122
    ActiveSheet.Range("D3").PasteSpecial Paste:=-4104
    Application.CutCopyMode = False
    Note "ccm0=" & CStr(Application.CutCopyMode)
    Note "pv=" & ActiveSheet.Range("D1").Value & "," & CStr(ActiveSheet.Range("D1").Font.Bold)
    Note "pf=" & CStr(IsEmpty(ActiveSheet.Range("D2").Value)) & "," & CStr(ActiveSheet.Range("D2").Font.Bold)
    Note "pa=" & ActiveSheet.Range("D3").Value & "," & CStr(ActiveSheet.Range("D3").Font.Bold)
    RangeCopyClipboardAndPasteSpecial = Finish()
End Function

Public Function WorkbookNamesAddRangeDelete() As String
    ActiveSheet.Range("B2").Value = 11: ActiveSheet.Range("C3").Value = 22
    ActiveWorkbook.Names.Add Name:="MyBlock", RefersTo:="=Sheet1!$B$2:$C$3"
    Note "cnt=" & CStr(ActiveWorkbook.Names.Count) & "," & ActiveWorkbook.Names("MyBlock").Name
    Note "addr=" & ActiveWorkbook.Names("MyBlock").RefersToRange.Address(False, False) & "," & ActiveSheet.Range("MyBlock").Address(False, False)
    Note "sum=" & CStr(Application.WorksheetFunction.Sum(ActiveSheet.Range("MyBlock")))
    ActiveWorkbook.Names("MyBlock").Delete
    Note "after=" & CStr(ActiveWorkbook.Names.Count)
    WorkbookNamesAddRangeDelete = Finish()
End Function

Public Function RangeFindNextAndPrevious() As String
    ActiveSheet.Range("A1").Value = "hit"
    ActiveSheet.Range("A2").Value = "skip"
    ActiveSheet.Range("A3").Value = "hit"
    ActiveSheet.Range("A4").Value = "hit"
    Dim f1 As Object, f2 As Object, f3 As Object, fp As Object
    Set f1 = ActiveSheet.Range("A1:A4").Find(What:="hit", LookAt:=1)
    Set f2 = ActiveSheet.Range("A1:A4").FindNext(f1)
    Set f3 = ActiveSheet.Range("A1:A4").FindNext(f2)
    Set fp = ActiveSheet.Range("A1:A4").FindPrevious(f3)
    Note "hits=" & f1.Address(False, False) & "," & f2.Address(False, False) & "," & f3.Address(False, False) & "," & fp.Address(False, False)
    RangeFindNextAndPrevious = Finish()
End Function

Public Function WorksheetFunctionStDevAndVar() As String
    ActiveSheet.Range("A1").Value = 2: ActiveSheet.Range("A2").Value = 4: ActiveSheet.Range("A3").Value = 4: ActiveSheet.Range("A4").Value = 4
    ActiveSheet.Range("A5").Value = 5: ActiveSheet.Range("A6").Value = 5: ActiveSheet.Range("A7").Value = 7: ActiveSheet.Range("A8").Value = 9
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note "sd=" & CStr(wf.Round(wf.StDev(ActiveSheet.Range("A1:A8")), 4)) & "," & CStr(wf.Round(wf.StDevP(ActiveSheet.Range("A1:A8")), 4))
    Note "vr=" & CStr(wf.Round(wf.Var(ActiveSheet.Range("A1:A8")), 4)) & "," & CStr(wf.Round(wf.VarP(ActiveSheet.Range("A1:A8")), 4))
    WorksheetFunctionStDevAndVar = Finish()
End Function

Public Function WorksheetFunctionFloorCeilingMRound() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note "fl=" & CStr(wf.Floor(3.7, 2)) & "," & CStr(wf.Floor(-3.7, -2))
    Note "cl=" & CStr(wf.Ceiling(3.2, 2)) & "," & CStr(wf.Ceiling(-3.2, -2))
    Note "mr=" & CStr(wf.MRound(10, 3)) & "," & CStr(wf.MRound(-10, -3)) & "," & CStr(wf.MRound(1.3, 0.2))
    WorksheetFunctionFloorCeilingMRound = Finish()
End Function

Public Function RangeDefaultValueLetAndCellsIndex() As String
    Range("A1") = 2
    Cells(1, 2) = 5
    ActiveSheet.Range("C1") = "hi"
    ActiveSheet.Cells(2, 1) = 9
    Note "v=" & CStr(Range("A1").Value) & "," & CStr(Range("B1").Value) & "," & CStr(Range("C1").Value) & "," & CStr(Range("A2").Value)
    RangeDefaultValueLetAndCellsIndex = Finish()
End Function

Public Function WorksheetFunctionFloorCeilingMRoundEdge() As String
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note "neg=" & CStr(wf.Ceiling(-2.5, 2)) & "," & CStr(wf.Floor(-2.5, 2)) & "," & CStr(wf.Ceiling(-2.5, 1)) & "," & CStr(wf.Floor(-2.5, 1))
    Note "eps=" & CStr(wf.Floor(0.9999999999999#, 1)) & "," & CStr(wf.Ceiling(0.0000000000001#, 1)) & "," & CStr(wf.MRound(0.4999999999999#, 1))
    WorksheetFunctionFloorCeilingMRoundEdge = Finish()
End Function

Public Function RangeReplaceFormulaAndCountIfBlankRange() As String
    ActiveSheet.Range("A1").Value = 2
    ActiveSheet.Range("B1").Formula = "=A1*2"
    Dim r1 As Boolean, r2 As Boolean
    r1 = ActiveSheet.Range("B1").Replace(What:="4", Replacement:="5", LookAt:=2)
    r2 = ActiveSheet.Range("B1").Replace(What:="zzz", Replacement:="qqq", LookAt:=2)
    Note "rep=" & CStr(r1) & "," & CStr(r2) & "," & ActiveSheet.Range("B1").Formula & "," & CStr(ActiveSheet.Range("B1").Value)
    ActiveSheet.Range("C1").Value = 0
    ActiveSheet.Range("C2").Value = ""
    ActiveSheet.Range("C3").ClearContents
    ActiveSheet.Range("C4").ClearContents
    Note "cif=" & CStr(Application.WorksheetFunction.CountIf(ActiveSheet.Range("C1:C3"), ActiveSheet.Range("C4")))
    RangeReplaceFormulaAndCountIfBlankRange = Finish()
End Function

Public Function SpecialCellsLastCellWithBoldAndNamesRefersToRange() As String
    ActiveSheet.Range("B2").Value = 42
    ActiveSheet.Range("D6").Font.Bold = True
    Note "last=" & Cells.SpecialCells(11).Address & "," & ActiveSheet.UsedRange.Address
    ActiveWorkbook.Names.Add Name:="nmb", RefersTo:=ActiveSheet.Range("B2")
    Note "nm1=" & ActiveWorkbook.Names("nmb").RefersTo
    ActiveSheet.Name = "Renamed"
    Note "nm2=" & ActiveWorkbook.Names("nmb").RefersTo & "," & CStr(ActiveSheet.Range("nmb").Value)
    SpecialCellsLastCellWithBoldAndNamesRefersToRange = Finish()
End Function

Public Function PasteSpecialTransposeOperationSkipBlanksAndTile() As String
    ActiveSheet.Range("A1").Value = 3
    ActiveSheet.Range("A2").Value = 4
    ActiveSheet.Range("A1:A2").Copy
    ActiveSheet.Range("B1").PasteSpecial Paste:=-4163, Transpose:=True
    Note "tr=" & CStr(ActiveSheet.Range("B1").Value) & "," & CStr(ActiveSheet.Range("C1").Value)
    ActiveSheet.Range("A1").Copy
    ActiveSheet.Range("D1:D3").PasteSpecial Paste:=-4163
    ActiveSheet.Range("D2").PasteSpecial Paste:=-4163, Operation:=2
    Note "tile=" & CStr(ActiveSheet.Range("D1").Value) & "," & CStr(ActiveSheet.Range("D2").Value) & "," & CStr(ActiveSheet.Range("D3").Value)
    ActiveSheet.Range("E1").Value = 10
    ActiveSheet.Range("E2").ClearContents
    ActiveSheet.Range("F1").Value = 88
    ActiveSheet.Range("F2").Value = 99
    ActiveSheet.Range("E1:E2").Copy
    ActiveSheet.Range("F1").PasteSpecial Paste:=-4163, SkipBlanks:=True
    Note "sb=" & CStr(ActiveSheet.Range("F1").Value) & "," & CStr(ActiveSheet.Range("F2").Value)
    PasteSpecialTransposeOperationSkipBlanksAndTile = Finish()
End Function

Public Function RangeCopyFormulaRelativeShift() As String
    ActiveSheet.Range("A1").Value = 2
    ActiveSheet.Range("B5").Value = 7
    ActiveSheet.Range("A5").Value = 11
    ActiveSheet.Range("B1").Value = 13
    ActiveSheet.Range("E1").Formula = "=A1*2+$A$1+$A1+A$1"
    ActiveSheet.Range("E1").Copy Destination:=ActiveSheet.Range("F5")
    Note "f=" & ActiveSheet.Range("F5").Formula
    RangeCopyFormulaRelativeShift = Finish()
End Function

Public Function WorkbookNamesShiftOnRowAndColInsertDelete() As String
    ActiveSheet.Range("A2").Value = 55
    ActiveWorkbook.Names.Add Name:="MyCell", RefersTo:="=Sheet1!$A$2"
    ActiveSheet.Rows(1).Insert
    Note "rins=" & ActiveWorkbook.Names("MyCell").RefersTo & "," & CStr(ActiveSheet.Range("MyCell").Value)
    ActiveSheet.Columns(1).Insert
    Note "cins=" & ActiveWorkbook.Names("MyCell").RefersTo & "," & CStr(ActiveSheet.Range("MyCell").Value)
    ActiveSheet.Rows(1).Delete
    Note "rdel=" & ActiveWorkbook.Names("MyCell").RefersTo & "," & CStr(ActiveSheet.Range("MyCell").Value)
    WorkbookNamesShiftOnRowAndColInsertDelete = Finish()
End Function

Public Function WorksheetFunctionUnicodeCountIfAndNames() As String
    ActiveSheet.Range("A1").Value = "caf" & ChrW(233)
    ActiveSheet.Range("A2").Value = "tea"
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note "w=" & CStr(wf.CountIf(ActiveSheet.Range("A1:A2"), "caf?")) & "," & CStr(wf.CountIf(ActiveSheet.Range("A1:A2"), "CAF" & ChrW(201)))
    ActiveWorkbook.Names.Add Name:="caf" & ChrW(233), RefersTo:="=Sheet1!$A$1"
    Note "nm=" & ActiveSheet.Range("CAF" & ChrW(201)).Value
    WorksheetFunctionUnicodeCountIfAndNames = Finish()
End Function

Public Function ColumnsAndRowsSparseCopyDestination() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A3").Value = 30
    ActiveSheet.Columns(1).Copy Destination:=ActiveSheet.Columns(5)
    Note "col=" & CStr(ActiveSheet.Range("E1").Value) & "," & CStr(ActiveSheet.Range("E3").Value)
    ActiveSheet.Range("B1").Value = 77
    ActiveSheet.Rows(1).Copy Destination:=ActiveSheet.Rows(4)
    Note "row=" & CStr(ActiveSheet.Range("A4").Value) & "," & CStr(ActiveSheet.Range("B4").Value) & "," & CStr(ActiveSheet.Range("E4").Value)
    ColumnsAndRowsSparseCopyDestination = Finish()
End Function

Public Function WorksheetFunctionIfsBlankRangeCriteria() As String
    ActiveSheet.Range("A1").Value = 0: ActiveSheet.Range("B1").Value = 10
    ActiveSheet.Range("A2").Value = "": ActiveSheet.Range("B2").Value = 20
    ActiveSheet.Range("A3").Value = 0: ActiveSheet.Range("B3").Value = 30
    ActiveSheet.Range("C1").ClearContents
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note "c=" & CStr(wf.CountIfs(ActiveSheet.Range("A1:A3"), ActiveSheet.Range("C1")))
    Note "s=" & CStr(wf.SumIfs(ActiveSheet.Range("B1:B3"), ActiveSheet.Range("A1:A3"), ActiveSheet.Range("C1")))
    WorksheetFunctionIfsBlankRangeCriteria = Finish()
End Function

Public Function DateCellValueTypeNameAndVarType() As String
    ActiveSheet.Range("A1").Value = DateSerial(2024, 1, 2)
    Dim v As Variant: v = ActiveSheet.Range("A1").Value
    Note "t=" & TypeName(v) & "," & CStr(VarType(v)) & "," & CStr(Year(v)) & "-" & CStr(Month(v)) & "-" & CStr(Day(v))
    ActiveSheet.Range("A2").Formula = "=A1+5"
    Note "f=" & CStr(CLng(ActiveSheet.Range("A2").Value))
    ActiveSheet.Range("A1:A2").ClearContents
    DateCellValueTypeNameAndVarType = Finish()
End Function

Public Function WorksheetFunctionTransposeColumnAndValueArray2D() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 20
    ActiveSheet.Range("A3").Value = 30
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim t1 As Variant: t1 = wf.Transpose(ActiveSheet.Range("A1:A3"))
    Dim t2 As Variant: t2 = wf.Transpose(ActiveSheet.Range("A1:A3").Value)
    Note "r=" & CStr(LBound(t1)) & ".." & CStr(UBound(t1)) & ":" & CStr(t1(1)) & "," & CStr(t1(3))
    Note "v=" & CStr(LBound(t2)) & ".." & CStr(UBound(t2)) & ":" & CStr(t2(1)) & "," & CStr(t2(3))
    WorksheetFunctionTransposeColumnAndValueArray2D = Finish()
End Function

Public Function RangeValue2DateSerialVsValue() As String
    ActiveSheet.Range("A1").Value = DateSerial(2024, 1, 2)
    ActiveSheet.Range("A2").Value = DateSerial(2024, 1, 5)
    Dim v1 As Variant: v1 = ActiveSheet.Range("A1").Value
    Dim v2 As Variant: v2 = ActiveSheet.Range("A1").Value2
    Dim mat As Variant: mat = ActiveSheet.Range("A1:A2").Value2
    Note "v1=" & TypeName(v1) & "," & CStr(VarType(v1))
    Note "v2=" & TypeName(v2) & "," & CStr(VarType(v2)) & "," & CStr(CLng(v2))
    Note "m=" & TypeName(mat(2, 1)) & "," & CStr(CLng(mat(2, 1)))
    ActiveSheet.Range("A1:A2").ClearContents
    RangeValue2DateSerialVsValue = Finish()
End Function

Public Function RangeFillDownAndFillRightFormulaShift() As String
    ActiveSheet.Range("A1").Value = 2: ActiveSheet.Range("A2").Value = 5: ActiveSheet.Range("A3").Value = 9
    ActiveSheet.Range("B1").Formula = "=A1*10"
    ActiveSheet.Range("B1:B3").FillDown
    ActiveSheet.Range("C1").Formula = "=B1+1"
    ActiveSheet.Range("C1:E1").FillRight
    Note "fd=" & ActiveSheet.Range("B3").Formula & "=" & CStr(ActiveSheet.Range("B3").Value)
    Note "fr=" & ActiveSheet.Range("E1").Formula & "=" & CStr(ActiveSheet.Range("E1").Value)
    RangeFillDownAndFillRightFormulaShift = Finish()
End Function

Public Function RangeRemoveDuplicatesSingleAndMultiCol() As String
    ActiveSheet.Range("A1").Value = "K": ActiveSheet.Range("B1").Value = "V"
    ActiveSheet.Range("A2").Value = "a": ActiveSheet.Range("B2").Value = 1
    ActiveSheet.Range("A3").Value = "A": ActiveSheet.Range("B3").Value = 2
    ActiveSheet.Range("A4").Value = "b": ActiveSheet.Range("B4").Value = 1
    ActiveSheet.Range("A5").Value = "a": ActiveSheet.Range("B5").Value = 1
    ActiveSheet.Range("A1:B5").RemoveDuplicates Columns:=Array(1, 2), Header:=1
    Note "m=" & ActiveSheet.Range("A2").Value & CStr(ActiveSheet.Range("B2").Value) & "," & ActiveSheet.Range("A3").Value & CStr(ActiveSheet.Range("B3").Value) & "," & ActiveSheet.Range("A4").Value & CStr(ActiveSheet.Range("B4").Value) & ",e=" & CStr(IsEmpty(ActiveSheet.Range("A5").Value))
    ActiveSheet.Range("A1:B4").RemoveDuplicates Columns:=1, Header:=1
    Note "s=" & ActiveSheet.Range("A2").Value & CStr(ActiveSheet.Range("B2").Value) & "," & ActiveSheet.Range("A3").Value & CStr(ActiveSheet.Range("B3").Value) & ",e=" & CStr(IsEmpty(ActiveSheet.Range("A4").Value))
    RangeRemoveDuplicatesSingleAndMultiCol = Finish()
End Function

Public Function RangeSortMultiKeyHeaderAndBlanksLast() As String
    ActiveSheet.Range("A1").Value = "Grp": ActiveSheet.Range("B1").Value = "Val"
    ActiveSheet.Range("A2").Value = "b": ActiveSheet.Range("B2").Value = 10
    ActiveSheet.Range("A3").Value = "": ActiveSheet.Range("B3").Value = 99
    ActiveSheet.Range("A4").Value = "A": ActiveSheet.Range("B4").Value = 30
    ActiveSheet.Range("A5").Value = "a": ActiveSheet.Range("B5").Value = 5
    ActiveSheet.Range("A6").Value = "b": ActiveSheet.Range("B6").Value = 2
    ActiveSheet.Range("A1:B6").Sort Key1:=ActiveSheet.Range("A1"), Order1:=1, Key2:=ActiveSheet.Range("B1"), Order2:=2, Header:=1
    Note "r=" & ActiveSheet.Range("A2").Value & CStr(ActiveSheet.Range("B2").Value) & "," & ActiveSheet.Range("A3").Value & CStr(ActiveSheet.Range("B3").Value) & "," & ActiveSheet.Range("A4").Value & CStr(ActiveSheet.Range("B4").Value) & "," & ActiveSheet.Range("A5").Value & CStr(ActiveSheet.Range("B5").Value) & ",last=" & CStr(IsEmpty(ActiveSheet.Range("A6").Value)) & ":" & CStr(ActiveSheet.Range("B6").Value)
    RangeSortMultiKeyHeaderAndBlanksLast = Finish()
End Function

Public Function RangeAutoFilterShowAllDataAndFilterMode() As String
    ActiveSheet.Range("A1").Value = "Tag": ActiveSheet.Range("B1").Value = "Amt"
    ActiveSheet.Range("A2").Value = "x": ActiveSheet.Range("B2").Value = 10
    ActiveSheet.Range("A3").Value = "y": ActiveSheet.Range("B3").Value = 25
    ActiveSheet.Range("A4").Value = "x": ActiveSheet.Range("B4").Value = 40
    ActiveSheet.Range("A1:B4").AutoFilter Field:=1, Criteria1:="x"
    Note "on=" & CStr(ActiveSheet.AutoFilterMode) & "," & CStr(ActiveSheet.FilterMode) & ",h=" & CStr(ActiveSheet.Rows(2).Hidden) & "," & CStr(ActiveSheet.Rows(3).Hidden) & "," & CStr(ActiveSheet.Rows(4).Hidden)
    ActiveSheet.ShowAllData
    Note "all=" & CStr(ActiveSheet.AutoFilterMode) & "," & CStr(ActiveSheet.FilterMode) & ",h3=" & CStr(ActiveSheet.Rows(3).Hidden)
    ActiveSheet.AutoFilterMode = False
    Note "off=" & CStr(ActiveSheet.AutoFilterMode)
    RangeAutoFilterShowAllDataAndFilterMode = Finish()
End Function

Public Function WorksheetFunctionSubtotalWithAutoFilterAndHidden() As String
    ActiveSheet.Range("A1").Value = "Grp": ActiveSheet.Range("B1").Value = "Val"
    ActiveSheet.Range("A2").Value = "a": ActiveSheet.Range("B2").Value = 10
    ActiveSheet.Range("A3").Value = "b": ActiveSheet.Range("B3").Value = 20
    ActiveSheet.Range("A4").Value = "a": ActiveSheet.Range("B4").Value = 30
    ActiveSheet.Range("A5").Value = "a": ActiveSheet.Range("B5").Value = 40
    ActiveSheet.Range("A1:B5").AutoFilter Field:=1, Criteria1:="a"
    ActiveSheet.Rows(4).Hidden = True
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note "s9=" & CStr(wf.Subtotal(9, ActiveSheet.Range("B2:B5"))) & ",s109=" & CStr(wf.Subtotal(109, ActiveSheet.Range("B2:B5")))
    Note "c2=" & CStr(wf.Subtotal(2, ActiveSheet.Range("B2:B5"))) & ",c102=" & CStr(wf.Subtotal(102, ActiveSheet.Range("B2:B5")))
    ActiveSheet.AutoFilterMode = False
    ActiveSheet.Rows(4).Hidden = True
    Note "noaf=" & CStr(wf.Subtotal(9, ActiveSheet.Range("B2:B5"))) & "," & CStr(wf.Subtotal(109, ActiveSheet.Range("B2:B5")))
    ActiveSheet.Rows(4).Hidden = False
    WorksheetFunctionSubtotalWithAutoFilterAndHidden = Finish()
End Function

Public Function WorksheetFunctionPercentileQuartileAndMode() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 20
    ActiveSheet.Range("A3").Value = 20
    ActiveSheet.Range("A4").Value = 40
    ActiveSheet.Range("A5").Value = 50
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim r As Object: Set r = ActiveSheet.Range("A1:A5")
    Note "p=" & CStr(wf.Percentile(r, 0.25)) & "," & CStr(wf.Percentile_Inc(r, 0.75))
    Note "q=" & CStr(wf.Quartile(r, 0)) & "," & CStr(wf.Quartile(r, 2)) & "," & CStr(wf.Quartile_Inc(r, 4))
    Note "m=" & CStr(wf.Mode(r)) & "," & CStr(wf.Mode_Sngl(r))
    WorksheetFunctionPercentileQuartileAndMode = Finish()
End Function

Public Function WorksheetFunctionPiRadiansDegreesGeomeanHarmean() As String
    ActiveSheet.Range("A1").Value = 4
    ActiveSheet.Range("A2").Value = 16
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Note "ang=" & CStr(Round(wf.Pi(), 6)) & "," & CStr(Round(wf.Radians(180), 6)) & "," & CStr(Round(wf.Degrees(wf.Pi() / 2), 6))
    Note "mean=" & CStr(Round(wf.Geomean(ActiveSheet.Range("A1:A2")), 6)) & "," & CStr(Round(wf.Harmean(ActiveSheet.Range("A1:A2")), 6))
    WorksheetFunctionPiRadiansDegreesGeomeanHarmean = Finish()
End Function

Public Function RangeCutDestinationShiftsFormulaAndClearsSource() As String
    ActiveSheet.Range("A1").Value = 3
    ActiveSheet.Range("A2").Value = 4
    ActiveSheet.Range("B1").Formula = "=A1*2"
    ActiveSheet.Range("B1").Cut Destination:=ActiveSheet.Range("C2")
    Note "src=" & CStr(IsEmpty(ActiveSheet.Range("B1").Value)) & ",dst=" & ActiveSheet.Range("C2").Formula & "=" & CStr(ActiveSheet.Range("C2").Value)
    RangeCutDestinationShiftsFormulaAndClearsSource = Finish()
End Function

Public Function RangeCommentsAddReadEditAndClear() As String
    Note "none=" & CStr(ActiveSheet.Range("A1").Comment Is Nothing)
    ActiveSheet.Range("A1").AddComment "first note"
    Note "t1=" & ActiveSheet.Range("A1").Comment.Text
    ActiveSheet.Range("A1").Comment.Text "updated"
    Note "t2=" & ActiveSheet.Range("A1").Comment.Text
    ActiveSheet.Range("A1").ClearComments
    Note "gone=" & CStr(ActiveSheet.Range("A1").Comment Is Nothing)
    RangeCommentsAddReadEditAndClear = Finish()
End Function

Public Function WorksheetProtectUnprotectAndPasswordCheck() As String
    Note "p0=" & CStr(ActiveSheet.ProtectContents)
    ActiveSheet.Protect Password:="sec"
    Note "p1=" & CStr(ActiveSheet.ProtectContents)
    On Error Resume Next
    Err.Clear
    ActiveSheet.Unprotect Password:="wrong"
    Dim badErr As Long: badErr = Err.Number
    Err.Clear
    ActiveSheet.Unprotect Password:="sec"
    Dim okErr As Long: okErr = Err.Number
    On Error GoTo 0
    Note "u=" & CStr(badErr) & "," & CStr(okErr) & "," & CStr(ActiveSheet.ProtectContents)
    WorksheetProtectUnprotectAndPasswordCheck = Finish()
End Function

Public Function WorksheetMoveBeforeAndAfterReordersSheets() As String
    Dim s1 As Worksheet: Set s1 = ActiveSheet
    Dim s2 As Worksheet: Set s2 = ActiveWorkbook.Worksheets.Add(After:=s1)
    s2.Name = "Two"
    Dim s3 As Worksheet: Set s3 = ActiveWorkbook.Worksheets.Add(After:=s2)
    s3.Name = "Three"
    s3.Move Before:=s1
    Note "m1=" & ActiveWorkbook.Worksheets(1).Name & "," & ActiveWorkbook.Worksheets(2).Name & "," & ActiveWorkbook.Worksheets(3).Name
    s3.Move After:=s2
    Note "m2=" & ActiveWorkbook.Worksheets(1).Name & "," & ActiveWorkbook.Worksheets(2).Name & "," & ActiveWorkbook.Worksheets(3).Name
    WorksheetMoveBeforeAndAfterReordersSheets = Finish()
End Function

Public Function RangeSpecialCellsConstantsFormulasAndBlanks() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 20
    ActiveSheet.Range("B1").Formula = "=A1+1"
    ActiveSheet.Range("B2").Formula = "=A2+1"
    ActiveSheet.Range("D2").Value = 99
    Note "c=" & ActiveSheet.Range("A1:C2").SpecialCells(2).Address(False, False)
    Note "f=" & ActiveSheet.Range("A1:C2").SpecialCells(-4123).Address(False, False)
    Note "b=" & ActiveSheet.Range("A1:C2").SpecialCells(4).Address(False, False)
    RangeSpecialCellsConstantsFormulasAndBlanks = Finish()
End Function

Public Function WorksheetHyperlinksAddInspectAndDelete() As String
    ActiveSheet.Hyperlinks.Add Anchor:=ActiveSheet.Range("A1"), Address:="https://example.com", TextToDisplay:="Home"
    ActiveSheet.Hyperlinks.Add Anchor:=ActiveSheet.Range("A2"), Address:="", SubAddress:="Sheet1!B2", TextToDisplay:="Jump"
    Note "cnt=" & CStr(ActiveSheet.Hyperlinks.Count)
    Note "h1=" & ActiveSheet.Hyperlinks(1).TextToDisplay & "|" & ActiveSheet.Hyperlinks(1).Range.Address(False, False)
    Note "h2=" & ActiveSheet.Hyperlinks(2).SubAddress & "|" & ActiveSheet.Range("A2").Value
    ActiveSheet.Hyperlinks(1).Delete
    Note "after=" & CStr(ActiveSheet.Hyperlinks.Count)
    WorksheetHyperlinksAddInspectAndDelete = Finish()
End Function

Public Function WorksheetFunctionCorrelSlopeInterceptAndRSq() As String
    ActiveSheet.Range("A1").Value = 1: ActiveSheet.Range("B1").Value = 3
    ActiveSheet.Range("A2").Value = 2: ActiveSheet.Range("B2").Value = 5
    ActiveSheet.Range("A3").Value = 3: ActiveSheet.Range("B3").Value = 7
    ActiveSheet.Range("A4").Value = 4: ActiveSheet.Range("B4").Value = 9
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim xs As Object: Set xs = ActiveSheet.Range("A1:A4")
    Dim ys As Object: Set ys = ActiveSheet.Range("B1:B4")
    Note "reg=" & CStr(Round(wf.Slope(ys, xs), 6)) & "," & CStr(Round(wf.Intercept(ys, xs), 6)) & "," & CStr(Round(wf.Correl(ys, xs), 6)) & "," & CStr(Round(wf.RSq(ys, xs), 6))
    WorksheetFunctionCorrelSlopeInterceptAndRSq = Finish()
End Function

Public Function WorksheetFunctionRankEqAndRankAvgTies() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("A2").Value = 30
    ActiveSheet.Range("A3").Value = 20
    ActiveSheet.Range("A4").Value = 20
    ActiveSheet.Range("A5").Value = 40
    Dim wf As Object: Set wf = Application.WorksheetFunction
    Dim r As Object: Set r = ActiveSheet.Range("A1:A5")
    Note "desc=" & CStr(wf.Rank_Eq(20, r, 0)) & "," & CStr(wf.Rank_Avg(20, r, 0))
    Note "asc=" & CStr(wf.Rank_Eq(20, r, 1)) & "," & CStr(wf.Rank_Avg(20, r, 1))
    WorksheetFunctionRankEqAndRankAvgTies = Finish()
End Function

Public Function RangeFormulaR1C1ReadAndWrite() As String
    ActiveSheet.Range("A1").Value = 10
    ActiveSheet.Range("B1").Value = 5
    ActiveSheet.Range("C1").FormulaR1C1 = "=RC[-2]+RC[-1]*2"
    ActiveSheet.Range("C2").FormulaR1C1 = "=R1C1+R[-1]C"
    Note "f1=" & ActiveSheet.Range("C1").Formula & "=" & CStr(ActiveSheet.Range("C1").Value) & "|" & ActiveSheet.Range("C1").FormulaR1C1
    Note "f2=" & ActiveSheet.Range("C2").Formula & "=" & CStr(ActiveSheet.Range("C2").Value) & "|" & ActiveSheet.Range("C2").FormulaR1C1
    RangeFormulaR1C1ReadAndWrite = Finish()
End Function

Public Function RangeBordersLineStyleWeightAndColor() As String
    ActiveSheet.Range("A1").Value = 42
    ActiveSheet.Range("A1").Borders.LineStyle = 1
    ActiveSheet.Range("A1").Borders.Weight = 2
    ActiveSheet.Range("A1").Borders.Color = 255
    Note "b=" & CStr(ActiveSheet.Range("A1").Borders.LineStyle) & "," & CStr(ActiveSheet.Range("A1").Borders.Weight) & "," & CStr(ActiveSheet.Range("A1").Borders.Color)
    RangeBordersLineStyleWeightAndColor = Finish()
End Function
