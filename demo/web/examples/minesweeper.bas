Attribute VB_Name = "BloodSweeper98"
Option Explicit

' BloodSweeper 98: 9 rows, 9 columns, 10 mines.
'
' The desktop calls Frame for each click and once a second. Action 0 only draws,
' 1 opens the cell, 2 places or removes a flag, 3 counts a second and 4 starts a
' new game. Everything above the "---" line of the result is the new state.
'
' State: the status, three digits of seconds, then one digit for each cell. The
' digit adds up 1 for a mine, 2 for an open cell and 4 for a flag.

Private Function IsOnBoard(ByVal x As Long, ByVal y As Long) As Boolean
    IsOnBoard = x >= 0 And x <= 8 And y >= 0 And y <= 8
End Function

' How many of the eight cells around a cell hold a mine.
Private Function MinesAround(ByVal cells As String, ByVal x As Long, ByVal y As Long) As Long
    Dim dx As Long, dy As Long, n As Long
    For dy = -1 To 1
        For dx = -1 To 1
            If IsOnBoard(x + dx, y + dy) Then
                If (CLng(Mid$(cells, (y + dy) * 9 + x + dx + 1, 1)) And 1) = 1 Then n = n + 1
            End If
        Next dx
    Next dy
    MinesAround = n
End Function

Private Function SetCell(ByVal cells As String, ByVal index As Long, ByVal value As Long) As String
    SetCell = Left$(cells, index) & value & Mid$(cells, index + 2)
End Function

' The first click decides where the mines are not.
Private Function PlaceMines(ByVal cells As String, ByVal safe As Long, ByVal seed As Long) As String
    Dim placed As Long, index As Long, value As Long
    Do While placed < 10
        seed = (seed * 211 + 1663) Mod 7875
        index = seed Mod 81
        value = CLng(Mid$(cells, index + 1, 1))
        If index <> safe And (value And 1) = 0 Then
            cells = SetCell(cells, index, value + 1)
            placed = placed + 1
        End If
    Loop
    PlaceMines = cells
End Function

' Opens a cell and, while no mine is near, everything around it.
Private Function OpenCells(ByVal cells As String, ByVal x As Long, ByVal y As Long) As String
    Dim waiting(0 To 80) As Long
    Dim count As Long, index As Long, nextIndex As Long, value As Long
    Dim dx As Long, dy As Long

    waiting(0) = y * 9 + x
    count = 1
    cells = SetCell(cells, waiting(0), CLng(Mid$(cells, waiting(0) + 1, 1)) + 2)
    Do While count > 0
        count = count - 1
        index = waiting(count)
        x = index Mod 9
        y = index \ 9
        If MinesAround(cells, x, y) = 0 Then
            For dy = -1 To 1
                For dx = -1 To 1
                    If IsOnBoard(x + dx, y + dy) Then
                        nextIndex = (y + dy) * 9 + x + dx
                        value = CLng(Mid$(cells, nextIndex + 1, 1))
                        ' Open cells and flags stay as they are.
                        If (value And 6) = 0 Then
                            cells = SetCell(cells, nextIndex, value + 2)
                            waiting(count) = nextIndex
                            count = count + 1
                        End If
                    End If
                Next dx
            Next dy
        End If
    Loop
    OpenCells = cells
End Function

Public Function Frame(ByVal state As String, ByVal action As Long, ByVal x As Long, ByVal y As Long, ByVal clock As Long) As String
    Dim status As Long, seconds As Long, cells As String
    Dim index As Long, value As Long, i As Long
    Dim flags As Long, hidden As Long, message As String, result As String

    ' Status: 0 is a new game, 1 plays, 2 is won, 3 is lost.
    If state = "" Or action = 4 Then
        For i = 1 To 81
            cells = cells & "0"
        Next i
    Else
        status = CLng(Left$(state, 1))
        seconds = CLng(Mid$(state, 2, 3))
        cells = Mid$(state, 5)
    End If

    If action = 3 And status = 1 And seconds < 999 Then seconds = seconds + 1

    If (action = 1 Or action = 2) And status < 2 And IsOnBoard(x, y) Then
        index = y * 9 + x
        value = CLng(Mid$(cells, index + 1, 1))
        If action = 2 And (value And 2) = 0 Then
            cells = SetCell(cells, index, value Xor 4)
        End If
        If action = 1 And (value And 6) = 0 Then
            If status = 0 Then
                cells = PlaceMines(cells, index, clock Mod 7875)
                status = 1
            End If
            If (value And 1) = 1 Then
                status = 3
                cells = SetCell(cells, index, value + 2)
                message = "critical|You found a mine. It found you too. Time: " & seconds & " s."
            Else
                cells = OpenCells(cells, x, y)
            End If
        End If
    End If

    For i = 1 To 81
        value = CLng(Mid$(cells, i, 1))
        If (value And 4) = 4 Then flags = flags + 1
        If (value And 3) = 0 Then hidden = hidden + 1
    Next i
    If status = 1 And hidden = 0 Then
        status = 2
        message = "info|Field cleared. No blood was spilled. Time: " & seconds & " s."
    End If

    result = status & Right$("000" & seconds, 3) & cells
    result = result & vbLf & "---" & vbLf
    result = result & "STATUS " & status & vbLf
    result = result & "MINES " & (10 - flags) & vbLf
    result = result & "SECONDS " & seconds & vbLf
    If message <> "" Then result = result & "MSGBOX " & message & vbLf

    ' Digits are open cells. Mines only show after the game.
    result = result & "TILES 9 9" & vbLf
    For i = 0 To 80
        value = CLng(Mid$(cells, i + 1, 1))
        If value = 3 Then
            result = result & "X"
        ElseIf (value And 2) = 2 Then
            result = result & MinesAround(cells, i Mod 9, i \ 9)
        ElseIf status = 3 And value = 4 Then
            result = result & "W"
        ElseIf (value And 4) = 4 Or (status = 2 And value = 1) Then
            result = result & "F"
        ElseIf status = 3 And value = 1 Then
            result = result & "M"
        Else
            result = result & "#"
        End If
        If i Mod 9 = 8 Then result = result & vbLf
    Next i
    Frame = result
End Function
