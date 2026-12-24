Attribute VB_Name = "WordScenarios"
Option Explicit

' Edits of a Word document that run in Word and on MockWordHost. scenarios.json says which
' document each one starts with. A function returns what it saw, and leaves a range in Probed
' whose boundaries are read afterwards.
Public Probed As Object

Private log As String

Private Sub Note(ByVal text As String)
    log = log & text & ";"
End Sub

' The error of the statement before, or 0.
Private Sub NoteError(ByVal label As String)
    Note label & "=" & Err.Number & " " & Err.Description
    Err.Clear
End Sub

Private Function Finish() As String
    Finish = log
    log = ""
End Function

Public Function ReplaceAndRead() As String
    Set Probed = ActiveDocument.Range(0, 5)
    Note Probed.Text
    Probed.Text = "Done"
    Note Probed.Text
    ReplaceAndRead = Finish()
End Function

Public Function Insert() As String
    Set Probed = ActiveDocument.Range(2, 2)
    Note "[" & Probed.Text & "]"
    Probed.Text = "--"
    Note Probed.Text
    Insert = Finish()
End Function

Public Function InsertAtStart() As String
    ActiveDocument.Range(0, 2).Font.Bold = True
    Set Probed = ActiveDocument.Range(0, 0)
    Probed.Text = "xy"
    InsertAtStart = Finish()
End Function

Public Function InsertAfterBold() As String
    ActiveDocument.Range(0, 2).Font.Bold = True
    Set Probed = ActiveDocument.Range(2, 2)
    Probed.Text = "xy"
    InsertAfterBold = Finish()
End Function

Public Function InsertBeforeBold() As String
    ActiveDocument.Range(2, 5).Font.Bold = True
    Set Probed = ActiveDocument.Range(2, 2)
    Probed.Text = "xy"
    InsertBeforeBold = Finish()
End Function

Public Function ReplaceOutOfBold() As String
    ActiveDocument.Range(0, 3).Font.Bold = True
    Set Probed = ActiveDocument.Range(2, 5)
    Probed.Text = "XY"
    ReplaceOutOfBold = Finish()
End Function

Public Function ReplaceIntoBold() As String
    ActiveDocument.Range(3, 5).Font.Bold = True
    Set Probed = ActiveDocument.Range(1, 5)
    Probed.Text = "XY"
    ReplaceIntoBold = Finish()
End Function

Public Function InsertAtParagraphStart() As String
    ActiveDocument.Range(6, 12).Font.Bold = True
    Set Probed = ActiveDocument.Range(6, 6)
    Note Probed.Font.Bold
    Probed.Text = "xy"
    InsertAtParagraphStart = Finish()
End Function

Public Function ReplaceWithNothing() As String
    ActiveDocument.Range(0, 3).Font.Bold = True
    Set Probed = ActiveDocument.Range(1, 4)
    Probed.Text = ""
    Note "[" & Probed.Text & "]"
    ReplaceWithNothing = Finish()
End Function

' The document is "a", a face of two UTF-16 units, and "b".
Public Function Astral() As String
    Note Len(ActiveDocument.Range(1, 3).Text)
    Note ActiveDocument.Range(3, 4).Text
    ActiveDocument.Range(3, 4).Font.Bold = True
    Set Probed = ActiveDocument.Range(1, 3)
    Probed.Text = "z"
    Note Probed.Text
    Astral = Finish()
End Function

' A range that starts and ends inside of the face.
Public Function HalfOfAstral() As String
    Set Probed = ActiveDocument.Range(1, 2)
    Note Len(Probed.Text)
    HalfOfAstral = Finish()
End Function

Public Function SecondParagraph() As String
    Set Probed = ActiveDocument.Range(6, 12)
    Note Probed.Text
    Probed.Text = "2nd"
    ActiveDocument.Range(6, 9).Font.Bold = True
    SecondParagraph = Finish()
End Function

Public Function InsertParagraph() As String
    Set Probed = ActiveDocument.Range(2, 3)
    Probed.Text = "1" & vbCr & "2"
    Note Len(Probed.Text)
    InsertParagraph = Finish()
End Function

Public Function ReplaceFinalMark() As String
    Set Probed = ActiveDocument.Range(0, 6)
    Note Len(Probed.Text)
    Probed.Text = "Done"
    Note Len(Probed.Text)
    ReplaceFinalMark = Finish()
End Function

Public Function InsertAfterFinalMark() As String
    On Error Resume Next
    Set Probed = ActiveDocument.Range(6, 6)
    NoteError "range"
    Probed.Text = "end"
    NoteError "text"
    InsertAfterFinalMark = Finish()
End Function

' An edit in front of a range that the program holds.
Public Function OtherRangeMoves() As String
    Set Probed = ActiveDocument.Range(3, 5)
    ActiveDocument.Range(0, 1).Text = "Dddd"
    Note Probed.Text
    OtherRangeMoves = Finish()
End Function

Public Function BoldValues() As String
    ActiveDocument.Range(0, 2).Font.Bold = True
    Note VarType(ActiveDocument.Range(0, 2).Font.Bold) & ":" & ActiveDocument.Range(0, 2).Font.Bold
    Note VarType(ActiveDocument.Range(3, 5).Font.Bold) & ":" & ActiveDocument.Range(3, 5).Font.Bold
    Note VarType(ActiveDocument.Range(0, 5).Font.Bold) & ":" & ActiveDocument.Range(0, 5).Font.Bold
    Note ActiveDocument.Range(1, 1).Font.Bold & "," & ActiveDocument.Range(4, 4).Font.Bold
    ActiveDocument.Range(3, 5).Font.Bold = 1
    ActiveDocument.Range(0, 1).Font.Bold = 0
    BoldValues = Finish()
End Function

Public Function InvalidRange() As String
    On Error Resume Next
    ActiveDocument.Range(0, 99).Text = "x"
    NoteError "past the end"
    ActiveDocument.Range(0, 7).Text = "x"
    NoteError "one past the end"
    ActiveDocument.Range(3, 1).Text = "x"
    NoteError "backwards"
    ActiveDocument.Range(-1, 1).Text = "x"
    NoteError "negative"
    ' The errors changed nothing, and the document can still be edited.
    Set Probed = ActiveDocument.Range(0, 1)
    Probed.Text = "D"
    NoteError "after"
    InvalidRange = Finish()
End Function

Public Function EditRefused() As String
    On Error Resume Next
    Set Probed = ActiveDocument.Range(0, 5)
    Probed.Text = "x"
    NoteError "text"
    Probed.Font.Bold = True
    NoteError "bold"
    Note Probed.Text
    EditRefused = Finish()
End Function

Public Function ClosedDocument() As String
    Dim child As Object
    Set child = ActiveDocument.Range(0, 5)
    ActiveDocument.Close 0
    On Error Resume Next
    child.Text = "late"
    NoteError "text"
    Note child.Font.Bold
    NoteError "bold"
    ClosedDocument = Finish()
End Function

' The rest edit the document next to, over and inside of a range that the program holds.
Private Sub HoldAndEdit(ByVal held_from As Long, ByVal held_to As Long, ByVal edit_from As Long, ByVal edit_to As Long, ByVal text As String)
    Set Probed = ActiveDocument.Range(held_from, held_to)
    ActiveDocument.Range(edit_from, edit_to).Text = text
End Sub

Public Sub HeldInsertAtStart()
    HoldAndEdit 2, 4, 2, 2, "XY"
End Sub

Public Sub HeldInsertAtEnd()
    HoldAndEdit 2, 4, 4, 4, "XY"
End Sub

Public Sub HeldInsertInside()
    HoldAndEdit 1, 4, 2, 2, "XY"
End Sub

Public Sub HeldEmptyInsert()
    HoldAndEdit 2, 2, 2, 2, "XY"
End Sub

Public Sub HeldReplaceBefore()
    HoldAndEdit 2, 4, 1, 2, "XYZ"
End Sub

Public Sub HeldReplaceAfter()
    HoldAndEdit 2, 4, 4, 5, "XYZ"
End Sub

Public Sub HeldReplaceOverStart()
    HoldAndEdit 2, 4, 1, 3, "XYZ"
End Sub

Public Sub HeldReplaceOverEnd()
    HoldAndEdit 2, 4, 3, 5, "XYZ"
End Sub

Public Sub HeldReplaceAround()
    HoldAndEdit 2, 4, 1, 5, "XYZ"
End Sub

Public Sub HeldReplaceSame()
    HoldAndEdit 2, 4, 2, 4, "XYZ"
End Sub

Public Sub HeldReplaceInside()
    HoldAndEdit 1, 5, 2, 4, "XYZ"
End Sub
