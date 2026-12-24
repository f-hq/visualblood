Attribute VB_Name = "BloodSnake98"
Option Explicit

' Blood Snake 98, on a worksheet of 20 columns and 15 rows.
'
' The desktop calls Frame once for each tick. It passes back the state that the
' last call returned, the key that was pressed (a Windows key code, or 0), and
' its clock. Everything above the "---" line of the result is the new state.
'
' State: status, direction, seed, apple, best score and length in four digits
' each, then the cell of every body part, head first. Cell = row * 20 + column.

Private Function Field(ByVal state As String, ByVal index As Long) As Long
    Field = CLng(Mid$(state, index * 4 + 1, 4))
End Function

Private Function Digits(ByVal n As Long) As String
    Digits = Right$("0000" & n, 4)
End Function

Private Function NextRandom(ByVal seed As Long) As Long
    NextRandom = (seed * 211 + 1663) Mod 7875
End Function

' Keys 37 to 40 are Left, Up, Right and Down. A snake cannot turn back on itself.
Private Function Turn(ByVal direction As Long, ByVal key As Long) As Long
    Turn = direction
    If key >= 37 And key <= 40 Then
        If Abs(key - direction) <> 2 Then Turn = key
    End If
End Function

Public Function Frame(ByVal state As String, ByVal key As Long, ByVal clock As Long) As String
    Dim body(0 To 300) As Long
    Dim board(0 To 299) As String
    Dim status As Long, direction As Long, seed As Long, apple As Long
    Dim best As Long, length As Long, score As Long
    Dim head As Long, column As Long, row As Long, i As Long
    Dim ate As Boolean, message As String, result As String

    ' Status: 0 waits for a key, 1 plays, 2 is over.
    If state <> "" Then
        status = Field(state, 0)
        best = Field(state, 4)
    End If

    If state = "" Or (status = 2 And key = 32) Then
        status = 0
        direction = 39
        seed = NextRandom(clock Mod 7875)
        length = 4
        For i = 0 To length - 1
            body(i) = 7 * 20 + 6 - i
        Next i
        apple = 7 * 20 + 14
    Else
        direction = Field(state, 1)
        seed = Field(state, 2)
        apple = Field(state, 3)
        length = Field(state, 5)
        For i = 0 To length - 1
            body(i) = Field(state, 6 + i)
        Next i
    End If

    If status = 0 And key >= 37 And key <= 40 Then status = 1

    If status = 1 Then
        direction = Turn(direction, key)
        column = body(0) Mod 20
        row = body(0) \ 20
        Select Case direction
            Case 37: column = column - 1
            Case 38: row = row - 1
            Case 39: column = column + 1
            Case 40: row = row + 1
        End Select

        If column < 0 Or column > 19 Or row < 0 Or row > 14 Then
            status = 2
            message = "You left the worksheet."
        Else
            head = row * 20 + column
            ate = (head = apple)
            ' The last part moves away in this tick, unless the snake grows.
            For i = 0 To length - 2
                If body(i) = head Then status = 2
            Next i
            If ate And body(length - 1) = head Then status = 2
            If status = 2 Then message = "Circular reference in cell " & Mid$("ABCDEFGHIJKLMNOPQRST", column + 1, 1) & (row + 1) & "."
        End If

        If status = 1 Then
            If ate Then length = length + 1
            For i = length - 1 To 1 Step -1
                body(i) = body(i - 1)
            Next i
            body(0) = head
        End If
    End If

    For i = 0 To length - 1
        board(body(i)) = "o"
    Next i
    board(body(length - 1)) = "t"
    board(body(0)) = Mid$("<^>v", direction - 36, 1)
    If status = 2 Then board(body(0)) = "X"

    If ate And status = 1 Then
        ' A random cell, or the next free one after it.
        seed = NextRandom(seed)
        apple = seed Mod 300
        i = 0
        Do While board(apple) <> "" And i < 300
            apple = (apple + 1) Mod 300
            i = i + 1
        Loop
        If i = 300 Then
            status = 2
            message = "No empty cells left. You win."
        End If
    End If
    If board(apple) = "" Then board(apple) = "*"

    score = length - 4
    If score > best Then best = score

    result = Digits(status) & Digits(direction) & Digits(seed) & Digits(apple) & Digits(best) & Digits(length)
    For i = 0 To length - 1
        result = result & Digits(body(i))
    Next i

    ' What the desktop draws. The snake gets faster with every apple.
    result = result & vbLf & "---" & vbLf
    result = result & "SCORE " & score & vbLf & "BEST " & best & vbLf
    If score < 25 Then
        result = result & "SPEED " & (150 - score * 3) & vbLf
    Else
        result = result & "SPEED 75" & vbLf
    End If
    If status = 0 Then result = result & "HINT Press an arrow key to start" & vbLf
    If message <> "" Then
        result = result & "MSGBOX critical|" & message & " Score: " & score & "." & vbLf
    End If
    result = result & "TILES 20 15" & vbLf
    For i = 0 To 299
        If board(i) = "" Then
            result = result & "."
        Else
            result = result & board(i)
        End If
        If i Mod 20 = 19 Then result = result & vbLf
    Next i
    Frame = result
End Function
