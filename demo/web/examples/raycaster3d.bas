Attribute VB_Name = "Dungeon3D"
Option Explicit

' BLOOD KEEP - a dungeon in classic Visual Basic.
'
' Find the Crypt Key, open the Crimson Gate and leave. The walls, the light, the foes and each of the
' 16,000 pixels are worked out here in whole numbers: a cell is 1024 units long, and a full turn has
' 1024 steps.
'
' The desktop calls Frame about 30 times a second. Frame returns the state of the game, a line with
' "---", and the picture.

Private Const WIDE As Long = 160        ' Pixels of the picture
Private Const HIGH As Long = 100
Private Const VIEW As Long = 88         ' Rows above the status strip
Private Const SIZE As Long = 24         ' Cells of the map in each direction
Private Const QUARTER As Long = 256     ' A quarter of a turn

' The keys add up. KEY_DEMO is for a keep behind another window: torches burn, but nobody bites.
Private Const KEY_FORWARD As Long = 1
Private Const KEY_BACK As Long = 2
Private Const KEY_LEFT As Long = 4
Private Const KEY_RIGHT As Long = 8
Private Const KEY_STEP_LEFT As Long = 16
Private Const KEY_STEP_RIGHT As Long = 32
Private Const KEY_MAP As Long = 64
Private Const KEY_FIRE As Long = 128
Private Const KEY_USE As Long = 256
Private Const KEY_DEMO As Long = 512

' Kinds of wall. Each one has a texture of 32 by 32 dots.
Private Const STONE As Long = 1
Private Const BLOODY As Long = 2
Private Const BANNER As Long = 3
Private Const GRATE As Long = 4
Private Const PILLAR As Long = 5
Private Const TORCH As Long = 6         ' 7 and 8 are two more pictures of its flame
Private Const DOOR As Long = 9
Private Const GATE As Long = 10
Private Const DAWN As Long = 11
Private Const PAVING As Long = 12

' Materials. Each one has twelve colours from dark to bright.
Private Const ROCK As Long = 0
Private Const CRIMSON As Long = 256
Private Const STEEL As Long = 512
Private Const AMBER As Long = 768
Private Const BONE As Long = 1024
Private Const FIRE As Long = 1280       ' These two shine in the dark
Private Const HEART As Long = 1536

' Things in the rooms, in the order of their sprites.
Private Const SKULL As Long = 0
Private Const VAMPIRE As Long = 1
Private Const CRYPT_KEY As Long = 2
Private Const CHALICE As Long = 3
Private Const VIAL As Long = 4
Private Const BOLT As Long = 5
Private Const SPARK As Long = 6

Private Const HUNTING As Long = 4       ' What a foe does. 0 to 3 are the ways it can wander

' Made for the first picture. None of this changes later.
Private isReady As Boolean
Private sine(0 To 1279) As Long
Private wallAt(0 To 575) As Long        ' Kind of wall in each cell, or 0
Private doorAt(0 To 575) As Long        ' Number of the door in each cell, or 0
Private glow(0 To 575) As Long          ' Light of the torches in each cell
Private doorCell(0 To 20) As Long
Private doorCount As Long
Private texture(0 To 13311) As Long
Private colourOf(0 To 1791) As Long     ' Colour of a material in a light
Private dither(0 To 15) As Long
Private rowReach(0 To 63) As Long       ' How far away the floor is in each row under the horizon,
Private rowLight(0 To 63) As Long       ' and how much light it has
Private sprite(0 To 1791) As Long
Private dimmed(0 To 47) As Long
Private digit(0 To 15) As String
Private kindOf(0 To 40) As Long
Private homeX(0 To 40) As Long, homeY(0 To 40) As Long
Private foeCount As Long, thingCount As Long, chaliceCount As Long
Private startX As Long, startY As Long

' The state of the game.
Private px As Long, py As Long, angle As Long, showMap As Long, health As Long, hasKey As Long
Private tick As Long, stride As Long, hurt As Long, recoil As Long, ended As Long, awake As Long
Private boltX As Long, boltY As Long, boltAngle As Long, boltLife As Long
Private locked As Long                  ' Pictures for which the strip says that the gate is locked
Private doorOpen(0 To 20) As Long       ' 0 is shut, 1024 is open, and more is how long it has waited
Private life(0 To 40) As Long           ' Strength of a foe, or 1 for a thing that is still there
Private atX(0 To 40) As Long, atY(0 To 40) As Long
Private mood(0 To 40) As Long, rest(0 To 40) As Long, pain(0 To 40) As Long
Private message As String

' The picture, and how far away the wall is in each column.
Private pixel(0 To 15999) As Long
Private depth(0 To 159) As Long

' ---- The keep ----

' # stone   R blood on stone   B banner   G grate   P pillar   T torch   - and | doors   X the gate
' E dawn   S start   s skull   h vampire   k key   c chalice   v vial
Private Function MapRow(ByVal row As Long) As String
    Select Case row
        Case 0: MapRow = "########################"
        Case 1: MapRow = "#.....#........#.......#"
        Case 2: MapRow = "#...c.T.P....P.T..c....#"
        Case 3: MapRow = "#S....|...s....|.......#"
        Case 4: MapRow = "#.....#.P....P.#....s..#"
        Case 5: MapRow = "###-T##........#RT#-T###"
        Case 6: MapRow = "#....v#.P....P.#...h...#"
        Case 7: MapRow = "#.....B........B.......#"
        Case 8: MapRow = "#..s..#.P....P.T.....c.#"
        Case 9: MapRow = "#.....R........#.......#"
        Case 10: MapRow = "###-######T-T###R#-#R###"
        Case 11: MapRow = "#.......#....#.....G.k.#"
        Case 12: MapRow = "B..P.P..#....T.....G...#"
        Case 13: MapRow = "#.......|....|.....##-##"
        Case 14: MapRow = "#..P.P..T....#..s......#"
        Case 15: MapRow = "#...c...R....#.......h.#"
        Case 16: MapRow = "#.......#....R.........#"
        Case 17: MapRow = "##T#B###T-T##T###B#-#B##"
        Case 18: MapRow = "#...h.............s....#"
        Case 19: MapRow = "#.v......P....P......v.#"
        Case 20: MapRow = "B........P....P........B"
        Case 21: MapRow = "#...c.............s....#"
        Case 22: MapRow = "####R##B#TXT#B##R#######"
        Case 23: MapRow = "##########E#############"
    End Select
End Function

Private Sub BuildKeep()
    Dim row As Long, column As Long, cell As Long, near As Long, pass As Long
    Dim mark As String

    ' The foes come first in the list of things, so that a loop can visit them alone.
    For pass = 1 To 2
        For row = 0 To SIZE - 1
            For column = 0 To SIZE - 1
                cell = row * SIZE + column
                mark = Mid$(MapRow(row), column + 1, 1)
                If pass = 1 Then
                    Select Case mark
                        Case "#": wallAt(cell) = STONE
                        Case "R": wallAt(cell) = BLOODY
                        Case "B": wallAt(cell) = BANNER
                        Case "G": wallAt(cell) = GRATE
                        Case "P": wallAt(cell) = PILLAR
                        Case "T": wallAt(cell) = TORCH
                        Case "E": wallAt(cell) = DAWN
                        Case "-", "|", "X"
                            doorCount = doorCount + 1
                            doorAt(cell) = doorCount
                            doorCell(doorCount) = cell
                        Case "S"
                            startX = column * 1024 + 512
                            startY = row * 1024 + 512
                        Case "s": AddThing SKULL, column, row
                        Case "h": AddThing VAMPIRE, column, row
                    End Select
                Else
                    Select Case mark
                        Case "k": AddThing CRYPT_KEY, column, row
                        Case "c": AddThing CHALICE, column, row
                        Case "v": AddThing VIAL, column, row
                    End Select
                End If
            Next column
        Next row
        If pass = 1 Then foeCount = thingCount
    Next pass

    ' A torch lights its own cell and the ones around it.
    For cell = SIZE + 1 To SIZE * (SIZE - 1) - 2
        For row = -1 To 1
            For column = -1 To 1
                near = cell + row * SIZE + column
                If wallAt(near) = TORCH And glow(cell) < 16 Then glow(cell) = glow(cell) + 8
            Next column
        Next row
    Next cell
End Sub

Private Sub AddThing(ByVal kind As Long, ByVal column As Long, ByVal row As Long)
    thingCount = thingCount + 1
    kindOf(thingCount) = kind
    homeX(thingCount) = column * 1024 + 512
    homeY(thingCount) = row * 1024 + 512
    If kind = CHALICE Then chaliceCount = chaliceCount + 1
End Sub

' ---- Textures ----

' A number from 0 to n - 1 that looks like chance and is always the same.
Private Function Chance(ByVal seed As Long, ByVal n As Long) As Long
    Chance = (((seed Mod 20011) * 7919 + 10473) Mod 65537) * 31 Mod 65521 Mod n
End Function

' Bricks of 16 by 8 dots with dark mortar.
Private Function Brick(ByVal u As Long, ByVal v As Long) As Long
    Dim course As Long, along As Long
    course = v \ 8
    along = (u + (course Mod 2) * 8) And 31
    If v Mod 8 = 7 Or along Mod 16 = 15 Then
        Brick = ROCK - 26
    Else
        Brick = ROCK + Chance(course * 8 + along \ 16, 9) - Chance(v * 32 + u, 5)
        If v Mod 8 = 0 Or along Mod 16 = 0 Then Brick = Brick + 7
        If v Mod 8 = 6 Then Brick = Brick - 6
    End If
End Function

' The flame of a torch in one of its three pictures, or -1 beside it.
Private Function Flame(ByVal u As Long, ByVal v As Long, ByVal picture As Long) As Long
    Dim middle As Long, reach As Long, away As Long
    Flame = -1
    If v < 3 + picture Or v > 14 Then Exit Function
    middle = 16 + ((v + picture * 3) \ 3 Mod 3) - 1
    reach = (v - 2 - picture) \ 2 + 1
    If v > 11 Then reach = 15 - v + 1
    away = Abs(u - middle)
    If away > reach Then Exit Function
    If away * 2 <= reach And v > 6 Then Flame = HEART + 12 Else Flame = FIRE + 60 - away * 18
End Function

Private Function Dot(ByVal kind As Long, ByVal u As Long, ByVal v As Long) As Long
    Dim fromMiddle As Long
    fromMiddle = Abs(u * 2 - 31)
    Dot = Brick(u, v)
    Select Case kind
        Case BLOODY
            If v < 4 + (u * u * 7 + u * 3) Mod 23 Then Dot = CRIMSON + 14 - v \ 2
            If v < 2 Then Dot = CRIMSON + 22
        Case BANNER
            If fromMiddle < 19 And v > 1 And v < 27 - (fromMiddle \ 4) * (u Mod 2) Then
                Dot = CRIMSON + 6 - (u Mod 5) * 3
                If fromMiddle > 15 Then Dot = AMBER + 6
                ' A drop of blood in bone.
                If v > 6 And v < 19 And fromMiddle <= (v - 6) \ 2 + 1 Then Dot = BONE + 10
                If v >= 16 And v < 21 And fromMiddle <= 22 - v Then Dot = BONE + 4
            End If
            If v = 1 And fromMiddle < 23 Then Dot = AMBER + 16
        Case GRATE
            Dot = ROCK - 32
            If u Mod 8 < 3 Then Dot = STEEL + 12 - (u Mod 8) * 9
            If v Mod 12 < 3 Then Dot = STEEL + 8 - (v Mod 12) * 6
            If u Mod 8 = 1 And v Mod 12 = 1 Then Dot = STEEL + 26
        Case PILLAR
            Dot = ROCK + 16 - fromMiddle \ 2 - (u Mod 6 \ 4) * 12
            If v < 4 Or v > 27 Then Dot = ROCK + 14 - (v Mod 4) * 6
        Case TORCH To TORCH + 2
            If Flame(u, v, kind - TORCH) >= 0 Then
                Dot = Flame(u, v, kind - TORCH)
            ElseIf v > 14 And v < 25 And fromMiddle < 5 - (v - 14) \ 4 Then
                Dot = STEEL + 8
            ElseIf v < 24 Then
                Dot = Dot + 20 - fromMiddle \ 2 - Abs(v - 10)
            End If
        Case DOOR
            Dot = CRIMSON - 12 - Chance((u \ 5) * 40 + v \ 9, 8) + (u Mod 5) * 2
            If u Mod 5 = 0 Then Dot = CRIMSON - 26
            If v Mod 13 > 9 Then Dot = STEEL + 2 - (v Mod 13 - 9) * 5
            If v Mod 13 = 11 And u Mod 5 = 2 Then Dot = STEEL + 28
            If u > 3 And u < 8 And v > 14 And v < 20 Then Dot = AMBER + 6
        Case GATE
            Dot = CRIMSON + 12 - fromMiddle \ 2
            If u Mod 8 = 0 Or v Mod 8 = 0 Then Dot = AMBER - 6
            If fromMiddle < 9 And v > 9 And v < 21 Then Dot = AMBER + 24 - Abs(v - 15) * 2
            If fromMiddle < 3 And v > 12 And v < 18 Then Dot = ROCK - 32
        Case DAWN
            Dot = FIRE + v * 2 - 40
            If fromMiddle < v - 4 Then Dot = HEART - 10
        Case PAVING
            Dot = ROCK - 12 + Chance((u \ 16) * 2 + v \ 16 + 91, 7) - Chance(v * 32 + u + 7, 4)
            If u Mod 16 = 0 Or v Mod 16 = 0 Then Dot = ROCK - 28
    End Select
End Function

' ---- Sprites ----

' Rows of 16 dots. A digit is a colour of the palette, and a dot lets the room shine through.
Private Function SpriteRows(ByVal kind As Long) As String
    Select Case kind
        Case SKULL
            SpriteRows = "......9..9......" & ".....99a.99.9..." & "...9.9aa9aa99..." & "..999ffffff999.." _
                & "..99ffffffff99.." & ".99ffffffffff99." & ".9ff000ff000ff9." & ".9ff0a0ff0a0ff9." _
                & "..9f000ff000f9.." & "..9fffff0ffff9.." & "...6fff000ff6..." & "....6ffffff6...." _
                & "....0f0ff0f0...." & "....6f0ff0f6...." & ".....666666....." & "......7887......"
        Case VAMPIRE
            SpriteRows = "......1111......" & ".....111111....." & "....11ffff11...." & "...71f0ff0f17..." _
                & "...78fa66af87..." & "...782ffff287..." & "...7760ff0677..." & "..778826628877.." _
                & ".77888899888877." & ".78818899881887." & ".7f718888817.f7." & "..7.18888881.7.." _
                & "....11888811...." & "....11188111...." & "...1111.1111...." & "..11..1.1..11..."
        Case CRYPT_KEY
            SpriteRows = "................" & "................" & "....dddd........" & "...dcccfd......." _
                & "..dc....cd......" & "..dc....cd......" & "..dc....cdddddd." & "..dc....cccccdc." _
                & "...dcccd....dcd." & "....dddd....dcd." & "............dc.." & "................" _
                & "................" & "................" & "................" & "................"
        Case CHALICE
            SpriteRows = "................" & "................" & "...cddddddddc..." & "...d99a99999d..." _
                & "...dd999999dd..." & "...cdddddfddc..." & "....cddddfdc...." & "....cddddddc...." _
                & ".....cdddfc....." & "......cddc......" & ".......dc......." & ".......dc......." _
                & ".......dc......." & "......cddc......" & ".....cddddc....." & "....cccccccc...."
        Case VIAL
            SpriteRows = "................" & "......6666......" & "......5665......" & ".......ff......." _
                & "......f..f......" & "......e..e......" & ".....e9999e....." & "....e9a99998e..." _
                & "...e9af999988e.." & "...e9aa999988e.." & "...e999999988e.." & "...e999999888e.." _
                & "....e9998888e..." & ".....eeeeeee...." & "................" & "................"
        Case BOLT
            SpriteRows = "................" & "................" & "......9..9......" & "....9.9999.9...." _
                & ".....99aa99....." & "...999aaaa999..." & "....9aaffaa9...." & "..99aaffffaa99.." _
                & "...9aaffffaa9..." & "....9aaffaa9...." & "...999aaaa999..." & ".....99aa99....." _
                & "....9.9999.9...." & "......9..9......" & "................" & "................"
        Case SPARK
            SpriteRows = "...9........9..." & ".....a....a....." & "..a....dd....a.." & "......d..d......" _
                & "9...a......a...9" & "....d..ff..d...." & "..d...f..f...d.." & "...d.f.dd.f.d..." _
                & "...d.f.dd.f.d..." & "..d...f..f...d.." & "....d..ff..d...." & "9...a......a...9" _
                & "......d..d......" & "..a....dd....a.." & ".....a....a....." & "...9........9..."
    End Select
End Function

' The gauntlet that casts, 32 by 24 dots.
Private Function HandRow(ByVal row As Long) As String
    Select Case row
        Case 0: HandRow = "..............999..............."
        Case 1: HandRow = "............99aaa99............."
        Case 2: HandRow = "...........99afaaa99............"
        Case 3: HandRow = "...........9aaffaaa9............"
        Case 4: HandRow = "........6..9aaaaaaa9..6........."
        Case 5: HandRow = ".......e6..99aaaaa99..6e........"
        Case 6: HandRow = ".......e5...99aaa99...5e........"
        Case 7: HandRow = "......ee5.....999.....5ee......."
        Case 8: HandRow = "......ee4..6.......6..4ee......."
        Case 9: HandRow = "......1e54.e6.....6e.45e1......."
        Case 10: HandRow = ".......1e54e5.6.6.5e45e1........"
        Case 11: HandRow = ".......11e5ee4e5e4ee5e11........"
        Case 12: HandRow = "........11e5e4e5e4e5e11........."
        Case 13: HandRow = ".........1155455545511.........."
        Case 14: HandRow = ".........1345555555431.........."
        Case 15: HandRow = ".........1334555554331.........."
        Case 16: HandRow = "..........13344444331..........."
        Case 17: HandRow = "..........1bcccccccb1..........."
        Case 18: HandRow = "..........1cddddddfc1..........."
        Case 19: HandRow = "..........1bcccccccb1..........."
        Case 20: HandRow = ".........177888888771..........."
        Case 21: HandRow = ".........1788889888871.........."
        Case 22: HandRow = "........17788889888771.........."
        Case 23: HandRow = "........178888898888871........."
    End Select
End Function

' ---- Tables ----

Private Sub MakeTables()
    Dim i As Long, k As Long, u As Long, v As Long, base As Long
    Dim ramps As String, rows As String

    For i = 0 To 1279
        sine(i) = CLng(Sin(i * 3.14159265358979 / 512) * 1024)
    Next i
    For i = 0 To 15
        digit(i) = Mid$("0123456789abcdef", i + 1, 1)
        dither(i) = CLng(Mid$("0426715313520647", i + 1, 1))
    Next i
    For i = 0 To 63
        rowReach(i) = 110592 \ (2 * i + 1)
        rowLight(i) = 48 - rowReach(i) \ 170
        If rowLight(i) < 0 Then rowLight(i) = 0
    Next i

    ' Rock, crimson, steel, amber, bone, and a flame with its heart. The first 32 lights are black.
    ramps = "011223344556" & "077788899aaa" & "0112eeeee6ff" & "0bbbccccdddf" & "012346ffffff" _
        & "0ccccccccddd" & "0ddddfffffff"
    For k = 0 To 6
        For i = 0 To 255
            v = (i - 32) \ 8
            If i < 32 Then v = 0
            If v > 11 Then v = 11
            colourOf(k * 256 + i) = HexDigit(Mid$(ramps, k * 12 + v + 1, 1))
        Next i
    Next k
    ' What becomes of each colour near by, further off and far away.
    ramps = "0123456789abcdef" & "01123457789bbc26" & "00112340777bb145"
    For i = 0 To 47
        dimmed(i) = HexDigit(Mid$(ramps, i + 1, 1))
    Next i

    For k = STONE To PAVING
        base = k * 1024 + 32
        For v = 0 To 31
            For u = 0 To 31
                texture(k * 1024 + v * 32 + u) = Dot(k, u, v) + 32
            Next u
        Next v
    Next k
    For k = SKULL To SPARK
        rows = SpriteRows(k)
        For i = 0 To 255
            sprite(k * 256 + i) = HexDigit(Mid$(rows, i + 1, 1))
        Next i
    Next k
End Sub

' The value of a digit from 0 to f, or -1 for a dot.
Private Function HexDigit(ByVal text As String) As Long
    HexDigit = InStr("0123456789abcdef", text) - 1
End Function

' ---- State ----

Private Sub NewGame()
    Dim i As Long
    px = startX: py = startY: angle = 0
    showMap = 1: health = 100: hasKey = 0
    tick = 0: stride = 0: hurt = 0: recoil = 0: ended = 0: awake = 0
    boltX = 0: boltY = 0: boltAngle = 0: boltLife = 0: locked = 0
    For i = 1 To doorCount
        doorOpen(i) = 0
    Next i
    For i = 1 To thingCount
        life(i) = 1
        If kindOf(i) = SKULL Then life(i) = 2
        If kindOf(i) = VAMPIRE Then life(i) = 3
        atX(i) = homeX(i): atY(i) = homeY(i)
        mood(i) = i Mod 4: rest(i) = 0: pain(i) = 0
    Next i
End Sub

Private Function Saved() As String
    Dim i As Long
    Saved = Join(Array(px, py, angle, showMap, health, hasKey, tick, stride, hurt, recoil, ended, awake, _
        boltX, boltY, boltAngle, boltLife, locked), " ")
    For i = 1 To doorCount
        Saved = Saved & " " & doorOpen(i)
    Next i
    For i = 1 To foeCount
        Saved = Saved & " " & Join(Array(life(i), atX(i), atY(i), mood(i), rest(i), pain(i)), " ")
    Next i
    For i = foeCount + 1 To thingCount
        Saved = Saved & " " & life(i)
    Next i
End Function

Private Sub Restore(ByVal state As String)
    Dim n As Variant, i As Long, at As Long
    n = Split(state, " ")
    px = CLng(n(0)): py = CLng(n(1)): angle = CLng(n(2)): showMap = CLng(n(3))
    health = CLng(n(4)): hasKey = CLng(n(5)): tick = CLng(n(6)): stride = CLng(n(7))
    hurt = CLng(n(8)): recoil = CLng(n(9)): ended = CLng(n(10)): awake = CLng(n(11))
    boltX = CLng(n(12)): boltY = CLng(n(13)): boltAngle = CLng(n(14)): boltLife = CLng(n(15))
    locked = CLng(n(16))
    at = 17
    For i = 1 To doorCount
        doorOpen(i) = CLng(n(at))
        at = at + 1
    Next i
    For i = 1 To thingCount
        life(i) = CLng(n(at))
        If i <= foeCount Then
            atX(i) = CLng(n(at + 1)): atY(i) = CLng(n(at + 2))
            mood(i) = CLng(n(at + 3)): rest(i) = CLng(n(at + 4)): pain(i) = CLng(n(at + 5))
            at = at + 5
        Else
            atX(i) = homeX(i): atY(i) = homeY(i)
        End If
        at = at + 1
    Next i
End Sub

' ---- The rules ----

Private Function IsBlocked(ByVal x As Long, ByVal y As Long) As Boolean
    Dim cell As Long
    cell = (y \ 1024) * SIZE + x \ 1024
    IsBlocked = wallAt(cell) <> 0
    If doorAt(cell) > 0 Then IsBlocked = doorOpen(doorAt(cell)) < 800
End Function

' Opens the door at a point. The last door is the gate, and that one needs the key.
Private Sub OpenDoor(ByVal x As Long, ByVal y As Long)
    Dim number As Long
    number = doorAt((y \ 1024) * SIZE + x \ 1024)
    If number = 0 Then Exit Sub
    If number = doorCount And hasKey = 0 Then
        locked = 60
    ElseIf doorOpen(number) = 0 Then
        doorOpen(number) = 1
    End If
End Sub

Private Sub MovePlayer(ByVal keys As Long)
    Dim dirX As Long, dirY As Long, moveX As Long, moveY As Long, reach As Long

    If (keys And KEY_LEFT) <> 0 Then angle = angle - 12
    If (keys And KEY_RIGHT) <> 0 Then angle = angle + 12
    angle = angle And 1023
    dirX = sine(angle + QUARTER)
    dirY = sine(angle)
    If (keys And KEY_FORWARD) <> 0 Then moveX = dirX: moveY = dirY
    If (keys And KEY_BACK) <> 0 Then moveX = moveX - dirX: moveY = moveY - dirY
    If (keys And KEY_STEP_LEFT) <> 0 Then moveX = moveX + dirY: moveY = moveY - dirX
    If (keys And KEY_STEP_RIGHT) <> 0 Then moveX = moveX - dirY: moveY = moveY + dirX
    moveX = moveX * 80 \ 1024
    moveY = moveY * 80 \ 1024
    If (keys And KEY_USE) <> 0 Then OpenDoor px + dirX, py + dirY

    ' Each axis is tested alone, so a wall lets you slide along it. A door opens when you walk into it.
    reach = Sgn(moveX) * 240
    If IsBlocked(px + moveX + reach, py) Then
        OpenDoor px + moveX + reach, py
    Else
        px = px + moveX
    End If
    reach = Sgn(moveY) * 240
    If IsBlocked(px, py + moveY + reach) Then
        OpenDoor px, py + moveY + reach
        If wallAt(((py + moveY + reach) \ 1024) * SIZE + px \ 1024) = DAWN Then ended = 1
    Else
        py = py + moveY
    End If
    If moveX <> 0 Or moveY <> 0 Then stride = (stride + 44) And 1023
End Sub

' Doors slide open, wait, and close again when nobody stands in them.
Private Sub MoveDoors()
    Dim i As Long, k As Long, isFree As Boolean
    For i = 1 To doorCount
        If doorOpen(i) > 0 Then
            If doorOpen(i) < 1024 Then
                doorOpen(i) = doorOpen(i) + 93
            ElseIf doorOpen(i) < 1160 Then
                doorOpen(i) = doorOpen(i) + 1
            ElseIf i < doorCount Then
                isFree = Abs(px - (doorCell(i) Mod SIZE) * 1024 - 512) + Abs(py - (doorCell(i) \ SIZE) * 1024 - 512) > 1100
                For k = 1 To foeCount
                    If (atY(k) \ 1024) * SIZE + atX(k) \ 1024 = doorCell(i) Then isFree = False
                Next k
                If isFree Then doorOpen(i) = 0
            End If
        End If
    Next i
End Sub

' Whether nothing stands between a point and the player.
Private Function CanSee(ByVal x As Long, ByVal y As Long) As Boolean
    Dim steps As Long, i As Long
    steps = (Abs(px - x) + Abs(py - y)) \ 300 + 1
    For i = 1 To steps - 1
        If IsBlocked(x + (px - x) * i \ steps, y + (py - y) * i \ steps) Then Exit Function
    Next i
    CanSee = True
End Function

Private Sub MoveFoes(ByVal isDemo As Boolean)
    Dim i As Long, dx As Long, dy As Long, far As Long, pace As Long
    For i = 1 To foeCount
        If life(i) <= 0 Then
            ' It dissolves.
            If rest(i) > 0 Then rest(i) = rest(i) - 1
        Else
            If rest(i) > 0 Then rest(i) = rest(i) - 1
            If pain(i) > 0 Then pain(i) = pain(i) - 1
            dx = px - atX(i): dy = py - atY(i)
            far = Abs(dx) + Abs(dy)
            If Not isDemo And (tick + i) Mod 5 = 0 Then
                If far < 9000 Then
                    If CanSee(atX(i), atY(i)) Then
                        mood(i) = HUNTING
                    ElseIf mood(i) = HUNTING Then
                        mood(i) = Chance(tick + i, 4)
                    End If
                End If
            End If
            pace = 40 - kindOf(i) * 12
            If mood(i) = HUNTING Then
                If far > 900 Then
                    dx = dx * pace * 4 \ (far * 3)
                    dy = dy * pace * 4 \ (far * 3)
                Else
                    If rest(i) = 0 Then
                        health = health - 8 - kindOf(i) * 5
                        hurt = 9
                        rest(i) = 28
                    End If
                    dx = 0: dy = 0
                End If
            Else
                dx = sine(mood(i) * QUARTER + QUARTER) * pace \ 2048
                dy = sine(mood(i) * QUARTER) * pace \ 2048
            End If
            If dx <> 0 Then
                If Not IsBlocked(atX(i) + dx + Sgn(dx) * 260, atY(i)) Then
                    atX(i) = atX(i) + dx
                ElseIf mood(i) <> HUNTING Then
                    mood(i) = Chance(tick + i * 7, 4)
                End If
            End If
            If dy <> 0 Then
                If Not IsBlocked(atX(i), atY(i) + dy + Sgn(dy) * 260) Then
                    atY(i) = atY(i) + dy
                ElseIf mood(i) <> HUNTING Then
                    mood(i) = Chance(tick + i * 7, 4)
                End If
            End If
        End If
    Next i
End Sub

' A bolt flies three steps in each picture, until it meets a foe or a wall. Then it is a spark.
Private Sub MoveBolt()
    Dim part As Long, i As Long
    If boltLife <= 0 Then Exit Sub
    boltLife = boltLife - 1
    If boltLife < 6 Then Exit Sub
    For part = 1 To 3
        For i = 1 To foeCount
            If life(i) > 0 And Abs(boltX - atX(i)) + Abs(boltY - atY(i)) < 520 Then
                life(i) = life(i) - 1
                pain(i) = 4
                mood(i) = HUNTING
                If life(i) = 0 Then rest(i) = 14
                boltLife = 5
                Exit Sub
            End If
        Next i
        If IsBlocked(boltX + sine(boltAngle + QUARTER) \ 8, boltY + sine(boltAngle) \ 8) Then
            boltLife = 5
            Exit Sub
        End If
        boltX = boltX + sine(boltAngle + QUARTER) \ 8
        boltY = boltY + sine(boltAngle) \ 8
    Next part
End Sub

Private Sub PickUp()
    Dim i As Long
    For i = foeCount + 1 To thingCount
        If life(i) = 1 And Abs(px - atX(i)) + Abs(py - atY(i)) < 700 Then
            If kindOf(i) <> VIAL Or health < 100 Then
                life(i) = 0
                If kindOf(i) = CRYPT_KEY Then hasKey = 1
                If kindOf(i) = VIAL Then health = health + 35
                If health > 100 Then health = 100
            End If
        End If
    Next i
End Sub

Private Function CountLeft(ByVal kind As Long) As Long
    Dim i As Long
    For i = 1 To thingCount
        If life(i) > 0 And (kindOf(i) = kind Or (kind = SKULL And kindOf(i) = VAMPIRE)) Then CountLeft = CountLeft + 1
    Next i
End Function

Private Sub Advance(ByVal keys As Long)
    Dim isDemo As Boolean
    isDemo = (keys And KEY_DEMO) <> 0
    tick = (tick + 1) Mod 60000
    If (keys And KEY_MAP) <> 0 Then showMap = 1 - showMap
    If isDemo Then
        ' Nobody plays yet, so look around, and let the door open now and then.
        If awake = 0 Then
            angle = (sine((tick * 2) And 1023) \ 11) And 1023
            If tick Mod 420 = 60 Then OpenDoor px + 5000, py
            MoveDoors
            MoveFoes True
        End If
        Exit Sub
    End If
    If ended <> 0 Then Exit Sub
    If (keys And 511) <> 0 Then awake = 1
    If hurt > 0 Then hurt = hurt - 1
    If recoil > 0 Then recoil = recoil - 1
    If locked > 0 Then locked = locked - 1
    MovePlayer keys
    If (keys And KEY_FIRE) <> 0 And recoil = 0 And boltLife = 0 Then
        recoil = 8
        boltLife = 45
        boltX = px: boltY = py: boltAngle = angle
    End If
    MoveDoors
    MoveBolt
    ' The foes wait for the first key.
    MoveFoes awake = 0
    PickUp

    If health <= 0 Then
        health = 0
        ended = 2
        message = "critical|The keep has claimed you. " & foeCount - CountLeft(SKULL) & " foes fell first."
    ElseIf ended = 1 Then
        message = "info|You see the dawn again, with " & chaliceCount - CountLeft(CHALICE) & " of " _
            & chaliceCount & " chalices and " & foeCount - CountLeft(SKULL) & " of " & foeCount & " foes slain."
    End If
End Sub

' ---- The picture ----

' One ray for each column walks from cell to cell until it meets a wall. Then the column is painted
' from the top to the bottom: ceiling, wall and floor.
Private Sub DrawRooms(ByVal horizon As Long)
    Dim column As Long, dirX As Long, dirY As Long, rayX As Long, rayY As Long
    Dim cell As Long, stepX As Long, stepY As Long, nextX As Long, nextY As Long
    Dim deltaX As Long, deltaY As Long, far As Long, half As Long, isSide As Boolean
    Dim kind As Long, door As Long, lit As Long, light As Long, flicker As Long
    Dim top As Long, bottom As Long, tall As Long, first As Long, base As Long
    Dim row As Long, at As Long, u As Long, v As Long, slope As Long, reach As Long
    Dim shade(0 To 3) As Long, flame As Long

    dirX = sine(angle + QUARTER)
    dirY = sine(angle)
    flicker = Chance(tick \ 3, 4)
    flame = tick \ 4 Mod 3

    For column = 0 To WIDE - 1
        rayX = dirX - dirY * (2 * column - 159) \ 240
        rayY = dirY + dirX * (2 * column - 159) \ 240
        cell = (py \ 1024) * SIZE + px \ 1024
        deltaX = 1048576
        deltaY = 1048576
        If rayX <> 0 Then deltaX = 1048576 \ Abs(rayX)
        If rayY <> 0 Then deltaY = 1048576 \ Abs(rayY)
        If rayX < 0 Then
            stepX = -1
            nextX = (px And 1023) * deltaX \ 1024
        Else
            stepX = 1
            nextX = (1024 - (px And 1023)) * deltaX \ 1024
        End If
        If rayY < 0 Then
            stepY = -SIZE
            nextY = (py And 1023) * deltaY \ 1024
        Else
            stepY = SIZE
            nextY = (1024 - (py And 1023)) * deltaY \ 1024
        End If

        Do
            lit = cell
            If nextX < nextY Then
                far = nextX
                nextX = nextX + deltaX
                cell = cell + stepX
                isSide = False
            Else
                far = nextY
                nextY = nextY + deltaY
                cell = cell + stepY
                isSide = True
            End If
            kind = wallAt(cell)
            door = doorAt(cell)
            If door > 0 Then
                ' A door stands in the middle of its cell. A ray may pass where it has slid away.
                If isSide Then
                    half = far + deltaY \ 2
                    u = (px + half * rayX \ 1024) And 1023
                    If half > nextX Then u = -1
                Else
                    half = far + deltaX \ 2
                    u = (py + half * rayY \ 1024) And 1023
                    If half > nextY Then u = -1
                End If
                If u >= doorOpen(door) Then
                    far = half
                    u = (u - doorOpen(door)) \ 32
                    kind = 9
                    If door = doorCount Then kind = 10
                End If
            End If
        Loop While kind = 0

        If far < 120 Then far = 120
        depth(column) = far
        If door = 0 Then
            If isSide Then u = ((px + far * rayX \ 1024) And 1023) \ 32 Else u = ((py + far * rayY \ 1024) And 1023) \ 32
        End If
        light = 58 - far \ 240
        If light < 6 Then light = 6
        light = light + glow(lit) * (4 + flicker) \ 6
        If isSide Then light = light - 7
        If kind = 6 Then kind = 6 + flame

        For v = 0 To 3
            shade(v) = dither(v * 4 + (column And 3))
        Next v
        tall = 110592 \ far
        top = horizon - tall \ 2
        bottom = top + tall
        first = top
        If first < 0 Then first = 0
        If bottom > VIEW Then bottom = VIEW

        ' The ceiling only knows how high it is.
        at = column
        For row = 0 To first - 1
            pixel(at) = colourOf(42 - row \ 3 + shade(row And 3))
            at = at + WIDE
        Next row
        slope = 2097152 \ tall
        v = (first - top) * slope
        base = kind * 1024 + u
        For row = first To bottom - 1
            pixel(at) = colourOf(texture(base + (v \ 65536) * 32) + light + shade(row And 3))
            v = v + slope
            at = at + WIDE
        Next row
        ' The floor is paved, and each row of it lies at a known distance.
        For row = bottom To VIEW - 1
            reach = rowReach(row - horizon)
            u = ((px + reach * rayX \ 1024) And 1023) \ 32
            v = ((py + reach * rayY \ 1024) And 1023) \ 32
            pixel(at) = colourOf(texture(12288 + v * 32 + u) + rowLight(row - horizon) + shade(row And 3))
            at = at + WIDE
        Next row
    Next column
End Sub

' Draws a thing where the walls are further away than it is. `fade` dots of 16 are missing.
Private Sub DrawSprite(ByVal kind As Long, ByVal x As Long, ByVal y As Long, ByVal horizon As Long, _
        ByVal part As Long, ByVal lift As Long, ByVal isWhite As Boolean, ByVal fade As Long)
    Dim dx As Long, dy As Long, away As Long, side As Long, tall As Long, across As Long
    Dim edge As Long, top As Long, column As Long, row As Long, u As Long, v As Long
    Dim first As Long, last As Long, at As Long, colour As Long, gloom As Long, base As Long, slope As Long

    dx = x - px
    dy = y - py
    away = (dx * sine(angle + QUARTER) + dy * sine(angle)) \ 1024
    If away < 260 Then Exit Sub
    side = (dy * sine(angle + QUARTER) - dx * sine(angle)) \ 1024
    tall = part * 1024 \ away
    If tall < 2 Then Exit Sub
    across = tall * 10 \ 9
    edge = 80 + side * 120 \ away - across \ 2
    ' `lift` is how high its lower edge is above the floor, in the same measure.
    top = horizon + (54 - part - lift) * 1024 \ away
    gloom = 0
    If away > 3600 Then gloom = 16
    If away > 7000 Then gloom = 32

    first = top
    If first < 0 Then first = 0
    last = top + tall - 1
    If last > VIEW - 1 Then last = VIEW - 1
    slope = 1048576 \ tall
    For column = edge To edge + across - 1
        If column >= 0 And column < WIDE Then
            If depth(column) > away Then
                u = (column - edge) * 16 \ across
                base = kind * 256 + u
                at = first * WIDE + column
                v = (first - top) * slope
                For row = first To last
                    colour = sprite(base + (v \ 65536) * 16)
                    If colour >= 0 Then
                        If fade = 0 Then
                            If isWhite Then pixel(at) = 15 Else pixel(at) = dimmed(gloom + colour)
                        ElseIf (((v \ 65536) * 7 + u * 5) And 15) >= fade Then
                            pixel(at) = 9
                        End If
                    End If
                    v = v + slope
                    at = at + WIDE
                Next row
            End If
        End If
    Next column
End Sub

Private Sub DrawThings(ByVal horizon As Long)
    Dim order(0 To 41) As Long, away(0 To 41) As Long
    Dim i As Long, k As Long, n As Long, far As Long, sway As Long

    ' The ones that are far away come first. Number 0 is the bolt.
    For i = 0 To thingCount
        If i = 0 Then
            far = 0
            If boltLife > 0 Then far = Abs(boltX - px) + Abs(boltY - py)
        Else
            far = 0
            If life(i) > 0 Or (i <= foeCount And rest(i) > 0) Then far = Abs(atX(i) - px) + Abs(atY(i) - py)
        End If
        If far > 0 And far < 16000 Then
            k = n
            Do While k > 0
                If away(k - 1) >= far Then Exit Do
                away(k) = away(k - 1)
                order(k) = order(k - 1)
                k = k - 1
            Loop
            away(k) = far
            order(k) = i
            n = n + 1
        End If
    Next i

    For k = 0 To n - 1
        i = order(k)
        sway = sine((tick * 24 + i * 200) And 1023) \ 256
        If i = 0 Then
            If boltLife > 5 Then
                DrawSprite BOLT, boltX, boltY, horizon, 30, 34, False, 0
            Else
                DrawSprite SPARK, boltX, boltY, horizon, 44 - boltLife * 4, 30, False, 0
            End If
        ElseIf i <= foeCount Then
            If life(i) > 0 Then
                DrawSprite kindOf(i), atX(i), atY(i), horizon, 66 + kindOf(i) * 20, (1 - kindOf(i)) * (18 + sway), pain(i) > 1, 0
            Else
                DrawSprite kindOf(i), atX(i), atY(i), horizon, 66 + kindOf(i) * 20, (1 - kindOf(i)) * 14, False, 16 - rest(i)
            End If
        Else
            DrawSprite kindOf(i), atX(i), atY(i), horizon, 40, 8 + sway, False, 0
        End If
    Next k
End Sub

Private Sub Fill(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal colour As Long)
    Dim row As Long, at As Long
    For row = y To y + h - 1
        For at = row * WIDE + x To row * WIDE + x + w - 1
            pixel(at) = colour
        Next at
    Next row
End Sub

Private Sub DrawHand()
    Dim row As Long, i As Long, x As Long, y As Long, colour As Long, dots As String
    x = 64 + sine(stride) \ 256
    y = VIEW - 25 + Abs(sine(stride + QUARTER)) \ 512 + recoil
    For row = 0 To 23
        If y + row < VIEW Then
            dots = HandRow(row)
            For i = 0 To 31
                colour = InStr("0123456789abcdef", Mid$(dots, i + 1, 1)) - 1
                If colour >= 0 Then
                    ' The orb glows, and right after a cast it is gone.
                    If row < 8 And (colour = 9 Or colour = 10 Or colour = 15) Then
                        If recoil > 3 Then colour = -1
                        If colour = 9 And tick \ 6 Mod 2 = 0 Then colour = 10
                    End If
                    If colour >= 0 Then pixel((y + row) * WIDE + x + i) = colour
                End If
            Next i
        End If
    Next row
End Sub

' Small pictures of 7 by 7 dots, and digits of 3 by 5.
Private Sub DrawMark(ByVal x As Long, ByVal y As Long, ByVal dots As String, ByVal w As Long, ByVal colour As Long)
    Dim i As Long
    For i = 0 To Len(dots) - 1
        If Mid$(dots, i + 1, 1) = "1" Then pixel((y + i \ w) * WIDE + x + i Mod w) = colour
    Next i
End Sub

Private Sub DrawNumber(ByVal x As Long, ByVal y As Long, ByVal number As Long, ByVal colour As Long)
    Dim i As Long, text As String
    text = CStr(number)
    For i = 1 To Len(text)
        DrawMark x + (i - 1) * 4, y, Mid$("111101101101111" & "010110010010111" & "111001111100111" & "111001111001111" _
            & "101101111001001" & "111100111001111" & "111100111101111" & "111001010010010" & "111101111101111" _
            & "111101111001111", CLng(Mid$(text, i, 1)) * 15 + 1, 15), 3, colour
    Next i
End Sub

Private Sub DrawStrip()
    Dim i As Long, colour As Long
    Fill 0, VIEW, WIDE, HIGH - VIEW, 1
    Fill 0, VIEW, WIDE, 1, 4
    Fill 0, VIEW + 1, WIDE, 1, 2
    ' Health
    DrawMark 3, VIEW + 4, "0110110" & "1111111" & "1111111" & "0111110" & "0011100" & "0001000", 7, 9
    Fill 12, VIEW + 4, 52, 6, 0
    colour = 9
    If health < 30 And tick \ 6 Mod 2 = 0 Then colour = 10
    If health > 0 Then
        Fill 13, VIEW + 5, (health + 1) \ 2, 4, colour
        Fill 13, VIEW + 5, (health + 1) \ 2, 1, 10
    End If
    DrawNumber 67, VIEW + 5, health, 15
    ' Key
    colour = 2
    If hasKey = 1 Then colour = 13
    DrawMark 85, VIEW + 5, "0110000000" & "1001111111" & "1001000101" & "0110000101", 10, colour
    ' Chalices
    DrawMark 102, VIEW + 4, "1111111" & "1111111" & "0111110" & "0011100" & "0001000" & "0111110", 7, 12
    DrawNumber 112, VIEW + 5, chaliceCount - CountLeft(CHALICE), 15
    DrawMark 116, VIEW + 5, "001001010100100", 3, 5
    DrawNumber 120, VIEW + 5, chaliceCount, 6
    ' Foes
    DrawMark 133, VIEW + 4, "0111110" & "1111111" & "1001001" & "1111111" & "0111110" & "0101010", 7, 6
    DrawNumber 143, VIEW + 5, CountLeft(SKULL), 15
End Sub

Private Sub DrawMap()
    Dim cell As Long, i As Long, colour As Long, at As Long
    Fill WIDE - SIZE - 4, 2, SIZE + 2, SIZE + 2, 2
    For cell = 0 To SIZE * SIZE - 1
        Select Case wallAt(cell)
            Case 0: colour = 0
            Case GRATE: colour = 14
            Case TORCH: colour = 12
            Case DAWN: colour = 15
            Case BANNER, BLOODY: colour = 8
            Case Else: colour = 4
        End Select
        If doorAt(cell) > 0 Then colour = 11
        If doorAt(cell) = doorCount Then colour = 9
        pixel((3 + cell \ SIZE) * WIDE + WIDE - SIZE - 3 + cell Mod SIZE) = colour
    Next cell
    For i = 1 To thingCount
        If life(i) > 0 Then
            colour = 10
            If kindOf(i) = CRYPT_KEY Or kindOf(i) = CHALICE Then colour = 13
            If kindOf(i) = VIAL Then colour = 9
            pixel((3 + atY(i) \ 1024) * WIDE + WIDE - SIZE - 3 + atX(i) \ 1024) = colour
        End If
    Next i
    ' You are white, and a dot in front of you shows where you look.
    at = (3 + py \ 1024) * WIDE + WIDE - SIZE - 3 + px \ 1024
    pixel(at) = 15
    pixel(at + CLng(sine(angle) / 1024) * WIDE + CLng(sine(angle + QUARTER) / 1024)) = 6
End Sub

' Sixteen colours. Pain turns all of them red, and the fire of the torches is never still.
Private Function Palette() As String
    Dim fire As String
    fire = Split("#d8761a,#e08222,#cc6c16,#e88c28", ",")(Chance(tick \ 3, 4))
    If hurt > 4 Then
        Palette = "#2a0206 #3c0408 #54080e #6c1016 #84201f #a03a30 #c0503e #6a0410 #a80c1c #e01c30 #ff5a58 #8c2410 #e05a1c #ff9a50 #7c3038 #ffb0a0"
    Else
        Palette = "#070205 #150a10 #261319 #3c2027 #573138 #7a4c4b #a47668 #4a0614 #8c0f22 #cc1a2f #ff4d50 #74350f " _
            & fire & " #ffd257 #5b687a #f6e8cc"
    End If
End Function

Public Function Frame(ByVal state As String, ByVal keys As Long, ByVal clock As Long) As String
    Dim horizon As Long, row As Long, at As Long, text As String, picture As String

    If Not isReady Then
        BuildKeep
        MakeTables
        isReady = True
    End If
    message = ""
    If state = "" Then NewGame Else Restore state
    Advance keys

    horizon = VIEW \ 2 + sine((stride * 2) And 1023) \ 700
    DrawRooms horizon
    DrawThings horizon
    If ended <> 2 Then DrawHand
    If showMap = 1 Then DrawMap
    DrawStrip

    For row = 0 To HIGH - 1
        text = ""
        For at = row * WIDE To row * WIDE + WIDE - 1
            text = text & digit(pixel(at))
        Next at
        picture = picture & text & vbLf
    Next row

    Frame = Saved() & vbLf & "---" & vbLf
    If message <> "" Then Frame = Frame & "MSGBOX " & message & vbLf
    If locked > 0 Then Frame = Frame & "HINT The Crimson Gate is locked. Find the Crypt Key." & vbLf
    Frame = Frame & "PALETTE " & Palette() & vbLf & "PIXELS " & WIDE & " " & HIGH & vbLf & picture
End Function
