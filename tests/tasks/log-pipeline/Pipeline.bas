Attribute VB_Name = "Pipeline"
Option Explicit

' Reads a web server log line by line and prints a report about its services.
Public Sub Report(ByVal log As String, ByVal slowText As String)
    Dim rest As String
    Dim line As String
    Dim services As New Collection
    Dim one As Service
    Dim bad As Long
    Dim total As Long

    rest = log
    Do While TakeLine(rest, line)
        If Len(line) > 0 Then
            total = total + 1
            If Not AddLine(services, line, CLng(slowText)) Then
                bad = bad + 1
                Debug.Print "skipped line " & total & ": " & Left$(line, 20)
            End If
        End If
    Loop

    Debug.Print total & " lines, " & bad & " skipped"
    For Each one In services
        Debug.Print one.Name & ": " & one.Hits & " hits, " & one.Failures & " failed, " _
            & one.Slow & " slow, mean " & one.MeanTime & " ms, worst " & one.Worst & " ms"
    Next one
End Sub

Private Function AddLine(ByVal services As Collection, ByVal line As String, ByVal slow As Long) As Boolean
    Dim name As String
    Dim status As Long
    Dim ms As Long
    Dim one As Service

    On Error GoTo Malformed
    name = Field(line, "svc")
    status = CLng(Field(line, "status"))
    ms = CLng(Field(line, "ms"))
    Set one = FindService(services, name)
    one.Count status, ms, slow
    AddLine = True
    Exit Function
Malformed:
    AddLine = False
End Function

' The service with this name. A new one is added when the Collection does not have it.
Private Function FindService(ByVal services As Collection, ByVal name As String) As Service
    On Error Resume Next
    Set FindService = services.Item(name)
    If Err.Number <> 0 Then
        Err.Clear
        Set FindService = New Service
        FindService.Name = name
        services.Add FindService, name
    End If
End Function
