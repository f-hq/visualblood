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
