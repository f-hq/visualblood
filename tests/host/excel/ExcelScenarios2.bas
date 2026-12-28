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
