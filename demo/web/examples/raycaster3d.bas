Attribute VB_Name = "Dungeon3D"
Option Explicit

' Dungeon 3D: a ray caster in whole numbers. One cell is 1024 units long, a full
' turn is 256 steps, and every pixel is worked out here.
'
' The desktop calls Frame for each picture. The keys add up: 1 forward, 2 back,
' 4 turn left, 8 turn right, 16 step left, 32 step right and 64 for the map.
' Everything above the "---" line of the result is the new state.
'
' State: x, y, angle, map on or off, and found, in five digits each.

' The dungeon. 1 and 3 are walls, 3 has bled, 2 is the way out. Try other maps.
Private Function MapRow(ByVal row As Long) As String
    Select Case row
        Case 0: MapRow = "1111111111111111"
        Case 1: MapRow = "1000000000110001"
        Case 2: MapRow = "1000000000110001"
        Case 3: MapRow = "1003001300000001"
        Case 4: MapRow = "1000000000110001"
        Case 5: MapRow = "1000000000111011"
        Case 6: MapRow = "1001003000110001"
        Case 7: MapRow = "1000000000100001"
        Case 8: MapRow = "1110111111101101"
        Case 9: MapRow = "1000100000001001"
        Case 10: MapRow = "1000100110001001"
        Case 11: MapRow = "1000000130001001"
        Case 12: MapRow = "1000100110001001"
        Case 13: MapRow = "1011100000001001"
        Case 14: MapRow = "1000001111110021"
        Case Else: MapRow = "1111111111111111"
    End Select
End Function

' Sine times 1024. The table holds a quarter turn, and symmetry gives the rest.
Private Function Sine(ByVal angle As Long) As Long
    Dim table As String, quarter As Long, i As Long
    table = "00000025005000750100012501500175020002240249027302970321034503690392"
    table = table & "04150438046004830505052605480569059006100630065006690688070607240742"
    table = table & "07590775079208070822083708510865087808910903091509260936094609550964"
    table = table & "09720980098709930999100410091013101610191021102310241024"
    angle = (angle + 1024) Mod 256
    quarter = angle \ 64
    i = angle Mod 64
    If quarter Mod 2 = 1 Then i = 64 - i
    Sine = CLng(Mid$(table, i * 4 + 1, 4))
    If quarter >= 2 Then Sine = -Sine
End Function

Private Function Field(ByVal state As String, ByVal index As Long) As Long
    Field = CLng(Mid$(state, index * 5 + 1, 5))
End Function

Private Function Digits(ByVal n As Long) As String
    Digits = Right$("00000" & n, 5)
End Function

Public Function Frame(ByVal state As String, ByVal keys As Long, ByVal clock As Long) As String
    Dim map(0 To 255) As Long, dither(0 To 15) As Long
    Dim wallTop(0 To 95) As Long, wallHeight(0 To 95) As Long
    Dim wallLight(0 To 95) As Long, wallAt(0 To 95) As Long, wallKind(0 To 95) As Long
    Dim x As Long, y As Long, angle As Long, showMap As Long, found As Long
    Dim dirX As Long, dirY As Long, moveX As Long, moveY As Long, reach As Long
    Dim rayX As Long, rayY As Long, cellX As Long, cellY As Long
    Dim stepX As Long, stepY As Long, nextX As Long, nextY As Long
    Dim deltaX As Long, deltaY As Long, distance As Long, isSide As Boolean
    Dim column As Long, row As Long, i As Long, u As Long, v As Long
    Dim light As Long, backLight As Long, colour As Long, mapX As Long
    Dim text As String, picture As String, message As String

    For row = 0 To 15
        text = MapRow(row)
        For i = 0 To 15
            map(row * 16 + i) = CLng(Mid$(text, i + 1, 1))
        Next i
    Next row

    If state = "" Then
        x = 1536
        y = 1536
        angle = 32
        showMap = 1
    Else
        x = Field(state, 0)
        y = Field(state, 1)
        angle = Field(state, 2)
        showMap = Field(state, 3)
        found = Field(state, 4)
    End If

    ' Turn and walk. Each axis is tested alone, so a wall lets you slide along it.
    If (keys And 64) <> 0 Then showMap = 1 - showMap
    If (keys And 4) <> 0 Then angle = angle - 3
    If (keys And 8) <> 0 Then angle = angle + 3
    angle = (angle + 256) Mod 256
    dirX = Sine(angle + 64)
    dirY = Sine(angle)
    If (keys And 1) <> 0 Then moveX = dirX: moveY = dirY
    If (keys And 2) <> 0 Then moveX = moveX - dirX: moveY = moveY - dirY
    If (keys And 16) <> 0 Then moveX = moveX + dirY: moveY = moveY - dirX
    If (keys And 32) <> 0 Then moveX = moveX - dirY: moveY = moveY + dirX
    moveX = moveX * 80 \ 1024
    moveY = moveY * 80 \ 1024
    reach = Sgn(moveX) * 220
    i = map((y \ 1024) * 16 + (x + moveX + reach) \ 1024)
    If i = 0 Then x = x + moveX
    If i = 2 And found = 0 Then found = 1: message = "You found the way out."
    reach = Sgn(moveY) * 220
    i = map(((y + moveY + reach) \ 1024) * 16 + x \ 1024)
    If i = 0 Then y = y + moveY
    If i = 2 And found = 0 Then found = 1: message = "You found the way out."

    ' One ray for each column walks from cell to cell until it meets a wall.
    For column = 0 To 95
        rayX = dirX - dirY * (2 * column - 95) \ 144
        rayY = dirY + dirX * (2 * column - 95) \ 144
        cellX = x \ 1024
        cellY = y \ 1024
        deltaX = 1048576
        deltaY = 1048576
        If rayX <> 0 Then deltaX = 1048576 \ Abs(rayX)
        If rayY <> 0 Then deltaY = 1048576 \ Abs(rayY)
        If rayX < 0 Then
            stepX = -1
            nextX = (x Mod 1024) * deltaX \ 1024
        Else
            stepX = 1
            nextX = (1024 - x Mod 1024) * deltaX \ 1024
        End If
        If rayY < 0 Then
            stepY = -1
            nextY = (y Mod 1024) * deltaY \ 1024
        Else
            stepY = 1
            nextY = (1024 - y Mod 1024) * deltaY \ 1024
        End If
        Do
            If nextX < nextY Then
                distance = nextX
                nextX = nextX + deltaX
                cellX = cellX + stepX
                isSide = False
            Else
                distance = nextY
                nextY = nextY + deltaY
                cellY = cellY + stepY
                isSide = True
            End If
            i = map(cellY * 16 + cellX)
        Loop While i = 0
        If distance < 100 Then distance = 100

        wallKind(column) = i
        ' 60 * 1024, written out: that product of two Integers would overflow.
        wallHeight(column) = 61440 \ distance
        wallTop(column) = (60 - wallHeight(column)) \ 2
        wallLight(column) = 122880 \ (1024 + distance \ 3)
        If isSide Then
            wallLight(column) = wallLight(column) * 3 \ 4
            wallAt(column) = ((x + distance * rayX \ 1024) Mod 1024) \ 32
        Else
            wallAt(column) = ((y + distance * rayY \ 1024) Mod 1024) \ 32
        End If
    Next column

    ' Ordered dither: it turns 112 levels of light into seven colours.
    For i = 0 To 15
        dither(i) = CLng(Mid$("00081002120414060311010915071305", i * 2 + 1, 2))
    Next i

    For row = 0 To 59
        text = ""
        If row < 30 Then backLight = (30 - row) \ 2 Else backLight = (row - 30) * 5 \ 3
        For column = 0 To 95
            v = row - wallTop(column)
            If v < 0 Or v >= wallHeight(column) Then
                light = backLight
            Else
                light = wallLight(column)
                u = wallAt(column)
                v = v * 32 \ wallHeight(column)
                If wallKind(column) = 2 Then
                    ' The way out: a bone frame around the night.
                    If u < 4 Or u > 27 Or v < 4 Then light = 200 Else light = 8
                ElseIf wallKind(column) = 3 And v < 5 + (u * u * 7 + u * 3) Mod 19 Then
                    light = 300
                ElseIf v Mod 8 = 0 Or (u + (v \ 8 Mod 2) * 8) Mod 16 = 0 Then
                    light = light \ 3
                End If
            End If
            If light >= 300 Then
                colour = 9
            ElseIf light >= 200 Then
                colour = 8
            Else
                colour = (light + dither((row Mod 4) * 4 + column Mod 4)) \ 16
                If colour > 7 Then colour = 7
            End If
            If showMap = 1 And column > 78 And row < 17 And row > 0 Then
                mapX = column - 79
                If mapX < 16 Then
                    i = map((row - 1) * 16 + mapX)
                    colour = 0
                    If i = 1 Or i = 3 Then colour = 4
                    If i = 2 Then colour = 8
                    If mapX = x \ 1024 And row - 1 = y \ 1024 Then colour = 9
                End If
            End If
            text = text & colour
        Next column
        picture = picture & text & vbLf
    Next row

    Frame = Digits(x) & Digits(y) & Digits(angle) & Digits(showMap) & Digits(found)
    Frame = Frame & vbLf & "---" & vbLf
    If message <> "" Then Frame = Frame & "MSGBOX info|" & message & " It was a wall texture all along." & vbLf
    Frame = Frame & "PALETTE #070203 #1b070b #320b12 #4d101a #6e1723 #93202d #b9303a #dd5a55 #f3dfb4 #ec1730" & vbLf
    Frame = Frame & "PIXELS 96 60" & vbLf & picture
End Function
