Attribute VB_Name = "Minutes"
Option Explicit

' Turns the notes of a meeting into a list of tasks for each person.
Public Sub Main()
    Dim notes As Collection
    Dim people As New Collection
    Dim person As Variant
    Dim note As Variant
    Set notes = CutAt("Mina: count the coffins; Lucy: order curtains; Mina: buy matches; nobody cares; Jonathan: write home", "; ")
    For Each note In notes
        If InStr(note, ": ") > 0 Then Remember people, Left$(note, InStr(note, ": ") - 1)
    Next note
    For Each person In people
        Debug.Print UCase$(person)
        For Each note In notes
            If Left$(note, Len(person) + 2) = person & ": " Then Debug.Print "  - " & Mid$(note, Len(person) + 3)
        Next note
    Next person
    Debug.Print notes.Count & " notes, " & people.Count & " people"
End Sub

Private Function CutAt(ByVal text As String, ByVal mark As String) As Collection
    Dim pos As Long
    Set CutAt = New Collection
    pos = InStr(text, mark)
    Do While pos > 0
        CutAt.Add Left$(text, pos - 1)
        text = Mid$(text, pos + Len(mark))
        pos = InStr(text, mark)
    Loop
    CutAt.Add text
End Function

' A key that is there already raises an error, so each name stays once.
Private Sub Remember(ByVal people As Collection, ByVal name As String)
    On Error Resume Next
    people.Add name, name
End Sub
