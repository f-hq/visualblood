Attribute VB_Name = "WordHarness"
Option Explicit

' Runs one scenario on a new document in Word and reports the document as it was left. This part
' needs Word itself, and MockWordHost has a runner of its own with the same report.

' Arguments, with a tab in between: macro, text in hexadecimal UTF-16, selection, mode, folder.
Public Function RunScenario(ByVal arguments As String) As String
    Dim part As Variant
    Dim doc As Document
    Dim report As String
    Dim answer As Variant
    Dim path As String
    Dim open_before As Long

    part = Split(arguments, vbTab)
    path = part(4) & "\fixture.docx"
    Set doc = Documents.Add
    doc.Content.Text = FromHex(part(1))
    If part(3) = "read-only" Then
        doc.SaveAs2 FileName:=path, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
        doc.Close wdDoNotSaveChanges
        Set doc = Documents.Open(FileName:=path, ReadOnly:=True, AddToRecentFiles:=False)
        If Not doc.ReadOnly Then Err.Raise vbObjectError + 1, , "the document is not read-only"
    ElseIf part(3) = "protected" Then
        doc.Protect Type:=wdAllowOnlyReading
    End If
    doc.Activate
    Selection.SetRange CLng(part(2)), CLng(part(2))
    report = "before|" & State(doc)

    open_before = Documents.Count
    Set WordScenarios.Probed = Nothing
    On Error Resume Next
    answer = Application.Run(part(0))
    report = report & vbLf & "error|" & Err.Number & "|" & ToHex(Err.Description)
    On Error GoTo 0
    report = report & vbLf & "answer|" & ToHex(CStr(answer))
    If Documents.Count < open_before Then
        RunScenario = report & vbLf & "closed|"
        Exit Function
    End If
    report = report & vbLf & "after|" & State(doc)
    If Not WordScenarios.Probed Is Nothing Then
        report = report & vbLf & "range|" & WordScenarios.Probed.Start & "|" & WordScenarios.Probed.End
    End If
    Set WordScenarios.Probed = Nothing

    If part(3) = "" Then
        path = part(4) & "\saved.docx"
        doc.SaveAs2 FileName:=path, FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
        doc.Close wdDoNotSaveChanges
        Set doc = Documents.Open(FileName:=path, ReadOnly:=True, AddToRecentFiles:=False)
        report = report & vbLf & "reopened|" & Content(doc)
    End If
    doc.Close wdDoNotSaveChanges
    RunScenario = report
End Function

Private Function State(ByVal doc As Document) As String
    State = Content(doc) & "|" & Selection.Start & "|" & Selection.End
End Function

' UTF-16 units, and one letter for each document position: b bold, - not bold, ? neither.
Private Function Content(ByVal doc As Document) As String
    Dim i As Long
    Dim mask As String
    For i = 0 To doc.Content.End - 1
        Select Case doc.Range(i, i + 1).Font.Bold
            Case True: mask = mask & "b"
            Case False: mask = mask & "-"
            Case Else: mask = mask & "?"
        End Select
    Next i
    Content = ToHex(doc.Content.Text) & "|" & mask
End Function

Private Function ToHex(ByVal text As String) As String
    Dim i As Long
    For i = 1 To Len(text)
        ToHex = ToHex & Right$("000" & Hex$(AscW(Mid$(text, i, 1))), 4)
    Next i
End Function

Private Function FromHex(ByVal digits As String) As String
    Dim i As Long
    For i = 1 To Len(digits) Step 4
        FromHex = FromHex & ChrW$(CLng("&H" & Mid$(digits, i, 4)))
    Next i
End Function
