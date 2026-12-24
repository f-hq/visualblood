Option Explicit

Public Sub Main()
    Dim part As Object
    Set part = ActiveDocument.Range(0, 5)
    part.Text = "Done"
    Set part = ActiveDocument.Range(0, 4)
    part.Font.Bold = True
End Sub
