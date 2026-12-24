Attribute VB_Name = "Engine"
Option Explicit

Private Type WinRect
    X As Long
    Y As Long
    R As Long
    B As Long
End Type
Private Type VPoint
    X As Long
    Y As Long
End Type
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal dc As LongPtr) As Long
Private Declare PtrSafe Function FindWindowExA Lib "user32" (ByVal p As LongPtr, ByVal c As LongPtr, ByVal cl As String, ByVal title As String) As LongPtr
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hwnd As LongPtr, ByRef r As WinRect) As Long
Private Declare PtrSafe Function CreateWindowExA Lib "user32" (ByVal ex As Long, ByVal cls As String, ByVal title As String, ByVal st As Long, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal parent As LongPtr, ByVal menu As LongPtr, ByVal inst As LongPtr, ByVal param As LongPtr) As LongPtr
Private Declare PtrSafe Function DestroyWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function StretchDIBits Lib "gdi32" (ByVal dc As LongPtr, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal sx As Long, ByVal sy As Long, ByVal sw As Long, ByVal sh As Long, ByRef pixels As Long, ByRef bmi As Long, ByVal usage As Long, ByVal rop As Long) As Long
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef v As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef v As Currency) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal k As Long) As Integer

Private Const SPR As Long = 164608
Private Const focal As Double = 195#
Private Const wallh As Double = 258#
 'Framebuffer is a top-down 32-bit DIB. Wall and sprite texels are palette indices.
Private art() As Byte, levels() As Byte, colour() As Byte
Private paint(0 To 106495) As Long
Private pix(0 To 63999) As Long, bmi(0 To 10) As Long
Private walls(0 To 4095) As Long, flr(0 To 4095) As Long, ceil(0 To 4095) As Long
Private lum(0 To 4095) As Long, hue(0 To 4095) As Long
Private zbuf(0 To 319) As Double
Private px As Double, py As Double, ang As Double, vx As Double, vy As Double
Private elapsed As Double, flash As Double, shake As Double, bob As Double
Private dc As LongPtr, panel As LongPtr, host As LongPtr, root As LongPtr
Private dw As Long, dh As Long, ox As Long, oy As Long
Private hz As Currency
Private midY As Long, pulse As Long, bright As Long, acid As Long



Private Declare PtrSafe Function PlaySoundA Lib "winmm.dll" (ByRef sample As Any, ByVal modHandle As LongPtr, ByVal flags As Long) As Long
Private Declare PtrSafe Function GetCursorPos Lib "user32" (ByRef p As VPoint) As Long
Private Declare PtrSafe Function SetCursorPos Lib "user32" (ByVal x As Long, ByVal y As Long) As Long
Private Declare PtrSafe Function ClientToScreen Lib "user32" (ByVal hwnd As LongPtr, ByRef p As VPoint) As Long
Private Declare PtrSafe Function SetCursor Lib "user32" (ByVal cur As LongPtr) As LongPtr
Private Declare PtrSafe Function LoadCursorA Lib "user32" (ByVal modHandle As LongPtr, ByVal num As LongPtr) As LongPtr
Private Declare PtrSafe Function PatBlt Lib "gdi32" (ByVal dc As LongPtr, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal op As Long) As Long
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr

Private Type Thing
    x As Double
    y As Double
    kind As Long
    life As Long
    awake As Boolean
    lastX As Double
    lastY As Double
    wait As Double
    pain As Double
    death As Double
    gait As Double
    rush As Double
    sector As Long
End Type
Private Type Missile
    x As Double
    y As Double
    dx As Double
    dy As Double
    ttl As Double
End Type
Private Type Debris
    x As Double
    y As Double
    height As Double
    dx As Double
    dy As Double
    vz As Double
    ttl As Double
    col As Long
End Type
Private items(1 To 200) As Thing, shots(1 To 40) As Missile, sparks(1 To 90) As Debris
Private zone(0 To 4095) As Long, zones(0 To 10) As String
Private nItems As Long, nEnemy As Long, nKills As Long, nFinal As Long
Private health As Long, ammo(1 To 2) As Long, gun As Long, card As Boolean, stash As Boolean
Private mode As Long, wasKey(0 To 255) As Boolean
Private msg As String, msgTime As Double, hitTime As Double, redTime As Double, greenTime As Double
Private fireTime As Double, gunDip As Double, toxin As Double, dryTime As Double
Private fwd As Double, strafe As Double, yaw As Double, pace As Double
Private turn As Double, moveF As Double, moveS As Double, runFast As Boolean, firing As Boolean
Private paused As Boolean, soundOn As Boolean, showFPS As Boolean, mapOn As Boolean, mouseOn As Boolean
Private mouseHome As VPoint, priorMouse As Boolean
Private gameFPS As Long
Private shotA() As Byte, shotB() As Byte, snarls() As Byte, doorFX() As Byte, layout() As Byte
Private glyph(0 To 127, 0 To 6) As Long, maskBit(0 To 4) As Long
Private firstInput As Boolean, stage As Long, isEnding As Boolean, inGame As Boolean
Private drawOrder(1 To 250) As Long, depths(1 To 250) As Double
Private Const WARM As Long = &HFFB64B
Private Const ICE As Long = &H70E8F8
Private Const PAPER As Long = &HF5E9D1
Private Const ALERT As Long = &HFF5034
Private Const NICE As Long = &H92F771
Private Const PI As Double = 3.14159265358979
Private Const BLACKFILL As Long = &H42

Private ui(0 To 17293) As Long

Private winW As Long, winH As Long
Private gateCell As Long, gateKind As Long, liftTime As Double
Private gateDepth(0 To 319) As Double, gateTop(0 To 319) As Long

Private Function ClockSec() As Double
    Dim t As Currency
    QueryPerformanceCounter t
    ClockSec = t / hz
End Function

Private Function Block(ByVal col As String) As Byte()
    Dim ar As Variant, s As String, i As Long, node As Object
    ar = ThisWorkbook.Worksheets("Assets").Range(col & "1:" & col & "48").Value2
    For i = 1 To 48
        s = s & ar(i, 1)
    Next
    Set node = CreateObject("MSXML2.DOMDocument.6.0").createElement("data")
    node.DataType = "bin.base64"
    node.Text = s
    Block = node.nodeTypedValue
End Function

Private Function cap(ByVal v As Long, ByVal lo As Long, ByVal hi As Long) As Long
    cap = v
    If v < lo Then cap = lo
    If v > hi Then cap = hi
End Function

Private Sub InitArt()
    Dim i As Long, k As Long, j As Long, r As Long, g As Long, b As Long
    Dim l As Double, rr As Double, gg As Double, bb As Double, u As Double
    art = Block("A")
    For k = 0 To 12
        For j = 0 To 31
            l = j / 21#
            For i = 0 To 255
                r = art(i * 3): g = art(i * 3 + 1): b = art(i * 3 + 2)
                u = l
                If (r > 225 And g < 95) Or (g > 191 And (r < 155 Or b > 204)) Then u = 0.63 + l * 0.55
                rr = r * u: gg = g * u: bb = b * u
                Select Case k
                Case 1: rr = rr * 1.53 + 12 * l: gg = gg * 0.55: bb = bb * 0.47
                Case 2: rr = rr * 0.58: gg = gg * 1.34: bb = bb * 0.66
                Case 3: rr = rr * 0.72: gg = gg * 1.03: bb = bb * 1.28
                Case 4: rr = rr * 1.32: gg = gg * 0.95: bb = bb * 0.67
                Case 5, 9: rr = rr * 1.28 + 5 * l: gg = gg * 0.74: bb = bb * 0.72
                Case 6, 10: rr = rr * 0.77: gg = gg * 1.19: bb = bb * 0.8
                Case 7, 11: rr = rr * 0.82: gg = gg * 1.02: bb = bb * 1.16
                Case 8, 12: rr = rr * 1.2: gg = gg * 0.97: bb = bb * 0.81
                End Select
                If k > 8 Then
                    rr = 0.5 * (rr + r * u): gg = 0.5 * (gg + g * u): bb = 0.5 * (bb + b * u)
                End If
                paint((k * 32 + j) * 256 + i) = cap(rr, 0, 255) * 65536 + cap(gg, 0, 255) * 256 + cap(bb + 2, 0, 255)
            Next
        Next
    Next
End Sub

Private Sub InitScreen()
    Dim desk As LongPtr, r As WinRect
    QueryPerformanceFrequency hz
    root = Application.hwnd
    desk = FindWindowExA(root, 0, "XLDESK", vbNullString)
    If desk <> 0 Then host = FindWindowExA(desk, 0, "EXCEL7", vbNullString)
    If host = 0 Then host = desk
    If host = 0 Then Err.Raise 5, , "No Excel worksheet window"
    GetClientRect host, r
    r.B = r.B - 26: r.R = r.R - 2
    winW = r.R: winH = r.B
    dw = r.R: dh = r.B
    If dh > dw * 0.625 Then dh = Int(dw * 0.625) Else dw = Int(dh * 1.6)
    ox = (r.R - dw) \ 2: oy = (r.B - dh) \ 2
    panel = CreateWindowExA(0, "STATIC", "", &H50000004, 0, 0, r.R, r.B, host, 0, 0, 0)
    If panel = 0 Then Err.Raise 5, , "Cannot create display"

    bmi(0) = 40: bmi(1) = 320: bmi(2) = -200: bmi(3) = &H200001
    DoEvents
End Sub
Private Sub Present()
    dc = GetDC(panel)
    If oy > 0 Then
        PatBlt dc, 0, 0, dw, oy, BLACKFILL
        PatBlt dc, 0, oy + dh, dw, oy + 2, BLACKFILL
    End If
    If ox > 0 Then
        PatBlt dc, 0, 0, ox, dh, BLACKFILL
        PatBlt dc, ox + dw, 0, ox + 2, dh, BLACKFILL
    End If
    StretchDIBits dc, ox, oy, dw, dh, 0, 0, 320, 200, pix(0), bmi(0), 0, &HCC0020
    ReleaseDC panel, dc: dc = 0
End Sub
Private Sub DropScreen()
    If dc <> 0 Then ReleaseDC panel, dc
    If panel <> 0 Then DestroyWindow panel
    dc = 0: panel = 0
End Sub

Private Sub Surfaces()
    Dim x As Long, y As Long, q As Long, s As Long, a As Long, b As Long
    Dim u As Long, v As Long, c As Long, j As Long, light As Long
    Dim dx As Double, dy As Double, fx As Double, fy As Double, dist As Double, fall As Long
    Dim lm As Long, tint As Long, mip As Long
    For y = 0 To 165
        dist = 129# / Abs(y - midY + 0.5)
        s = y * 320
        If dist > 22 Then
            For x = s To s + 319: pix(x) = &H5080C: Next
        Else
            dx = -vy * dist / focal: dy = vx * dist / focal
            fx = px + vx * dist - 159.5 * dx
            fy = py + vy * dist - 159.5 * dy
            fall = dist * 1.6 - bright
            If dist > 4.7 Then mip = 477866 Else mip = 0
            For x = 0 To 319
                u = Int(fx * 64): v = Int(fy * 64)
                q = ((u And 4032) \ 64) + (v And 4032)
                j = (u And 63) + (v And 63) * 64
                If y < midY Then
                    c = ceil(q)
                Else
                    c = flr(q)
                    If c = 99072 Then c = acid
                End If
                lm = ((u And 4088) \ 8) + (v And 4088) * 64&
                light = levels(lm) - fall: tint = colour(lm)
                If tint = 1 Then light = light + pulse
                If light < 2 Then light = 2 Else If light > 31 Then light = 31
                pix(s + x) = paint(tint * 8192& + light * 256 + art(mip + c + j))
                fx = fx + dx: fy = fy + dy
            Next
        End If
    Next
End Sub

Private Sub Cast()
    Dim x As Long, y As Long, side As Long, tex As Long, tile As Long, m As Long, old As Long
    Dim sx As Long, sy As Long, top As Long, bot As Long, idx As Long, tx As Long, lut As Long, l As Long
    Dim rx As Double, ry As Double, dx As Double, dy As Double, ex As Double, ey As Double
    Dim dist As Double, h As Double, u As Double, v As Double, stepV As Double
    Dim gateDist As Double, gateSide As Long
    For x = 0 To 319
        gateDist = 0: gateDepth(x) = 100
        u = (x - 159.5) / focal
        rx = vx - vy * u: ry = vy + vx * u
        m = Int(px) + Int(py) * 64
        dx = 1# / (Abs(rx) + 0.00000001): dy = 1# / (Abs(ry) + 0.00000001)
        If rx < 0 Then sx = -1: ex = (px - Int(px)) * dx Else sx = 1: ex = (Int(px) + 1 - px) * dx
        If ry < 0 Then sy = -64: ey = (py - Int(py)) * dy Else sy = 64: ey = (Int(py) + 1 - py) * dy
        Do
            old = m
            If ex < ey Then
                dist = ex: ex = ex + dx: m = m + sx: side = 0
            Else
                dist = ey: ey = ey + dy: m = m + sy: side = 1
            End If
            If m = gateCell And liftTime > 0 Then gateDist = dist: gateSide = side
            tile = walls(m)
        Loop While tile = 0
        zbuf(x) = dist
        If side = 0 Then u = py + dist * ry Else u = px + dist * rx
        tx = Int((u - Int(u)) * 64)
        If (side = 0 And rx < 0) Or (side = 1 And ry > 0) Then tx = 63 - tx
        tex = 768 + tile * 4096 + tx
        If dist > 7 Then tex = tex + 477866
        h = wallh / dist
        top = Int(midY - h * 0.5 + 0.5): bot = Int(midY + h * 0.5 - 0.5)
        If top < 0 Then top = 0
        If bot > 165 Then bot = 165
        l = lum(old) + 2 - side * 3 - dist * 1.39 + bright
        If hue(old) = 8192 Then l = l + pulse
        lut = cap(l, 3, 31) * 256 + hue(old)
        stepV = 64 / h: v = 32 + (top - midY + 0.5) * stepV
        If v < 0 Then v = 0
        idx = x + top * 320
        For y = top To bot
            pix(idx) = paint(lut + art(tex + (Int(v) And 63) * 64))
            idx = idx + 320: v = v + stepV
        Next
        If gateDist > 0 Then GateColumn x, gateDist, rx, ry, gateSide
    Next
End Sub

Private Sub DrawSprite(ByVal id As Long, ByVal cx As Long, ByVal foot As Long, ByVal w As Long, ByVal h As Long, ByVal depth As Double, ByVal lut As Long, Optional ByVal flip As Boolean = False)
    Dim leftX As Long, y0 As Long, x As Long, y As Long, u As Long, v As Double, dv As Double
    Dim s As Long, a As Long, n As Long, c As Long, lastX As Long, lastY As Long, startY As Long, firstY As Long
    If h <= 0 Or w <= 0 Then Exit Sub
    leftX = cx - w \ 2: y0 = foot - h
    startY = cap(y0, 0, 176): lastY = cap(foot - 1, -1, 175)
    lastX = cap(leftX + w - 1, -1, 319)
    dv = 128# / h
    For x = cap(leftX, 0, 320) To lastX
        If depth < zbuf(x) Then
            u = Int((x - leftX) * 128# / w)
            If flip Then u = 127 - u
            s = SPR + id * 16384 + u
            firstY = startY
            If depth > gateDepth(x) And firstY <= gateTop(x) Then firstY = gateTop(x) + 1
            v = (firstY - y0) * dv
            n = firstY * 320 + x
            For y = firstY To lastY
                c = art(s + Int(v) * 128)
                If c <> 255 Then pix(n) = paint(lut + c)
                n = n + 320: v = v + dv
            Next
        End If
    Next
End Sub





Private Function CellId(ByVal x As Double, ByVal y As Double) As Long
    CellId = Int(x) + 64 * Int(y)
End Function

Private Sub LoadData()
    Dim i As Long, j As Long, k As Long
    InitArt
    BuildStrip
    layout = Block("F")
    levels = Block("G"): colour = Block("H")
    shotA = Block("B"): snarls = Block("C"): doorFX = Block("D"): shotB = Block("E")
    k = UBound(layout) - 895
    For i = 0 To 127
        For j = 0 To 6
            glyph(i, j) = layout(k + 7 * i + j)
        Next
    Next
    For j = 0 To 4: maskBit(j) = 2 ^ (4 - j): Next
    zones(1) = "BERTH 01": zones(2) = "FOUNDRY": zones(3) = "FREIGHT HALL"
    zones(4) = "SERVICE DUCTS": zones(5) = "PUMP STATION": zones(6) = "COOLANT"
    zones(7) = "REACTOR": zones(8) = "TRANSIT": zones(9) = "EVAC BAY": zones(10) = "ARMORY"
    soundOn = True
End Sub
Private Sub Sfx(ByVal id As Long)
    If Not soundOn Then Exit Sub
    Select Case id
        Case 1: PlaySoundA shotA(0), 0, 7
        Case 2: PlaySoundA shotB(0), 0, 7
        Case 3: PlaySoundA doorFX(0), 0, 7
        Case 4: PlaySoundA snarls(0), 0, 23
    End Select
End Sub
Private Sub Notify(ByVal text As String, Optional ByVal duration As Double = 1.6)
    msg = text: msgTime = duration
End Sub

Private Sub ResetGame()
    Dim i As Long, j As Long
    For i = 0 To 4095
        walls(i) = layout(i)
        flr(i) = 768 + layout(4096 + i) * 4096&
        ceil(i) = 768 + layout(8192 + i) * 4096&
        lum(i) = layout(12288 + i)
        hue(i) = layout(16384 + i) * 8192&
        zone(i) = layout(20480 + i)
    Next
    Erase items: Erase shots: Erase sparks
    nItems = layout(24576): nEnemy = 0: nFinal = 0: nKills = 0
    For i = 1 To nItems
        j = 24577 + (i - 1) * 3
        With items(i)
            .kind = layout(j): .x = layout(j + 1) + 0.5: .y = layout(j + 2) + 0.5
            .sector = zone(CellId(.x, .y))
            If .kind <= 2 Then
                nEnemy = nEnemy + 1
                .life = 48 + (.kind - 1) * 39
                If .sector = 9 Then nFinal = nFinal + 1: .life = .life + 22
                .wait = 0.84 + (i Mod 7) * 0.14
            End If
        End With
    Next
    px = 9.5: py = 56.15: ang = -PI * 0.5: vx = 0: vy = -1
    health = 100: ammo(1) = 60: ammo(2) = 12: gun = 1
    card = False: stash = False: firstInput = False: mapOn = False
    mode = 0: elapsed = 0: fireTime = 0: dryTime = 0: toxin = 0
    flash = 0: hitTime = 0: redTime = 0: greenTime = 0: shake = 0
    fwd = 0: strafe = 0: yaw = 0: bob = 0: pace = 0: gunDip = 0
    stage = 1: msgTime = 0: midY = 83: liftTime = 0: gateCell = -1
    paused = False: turn = 0: moveF = 0: moveS = 0: firing = False
End Sub

Private Function FreeAt(ByVal x As Double, ByVal y As Double, ByVal r As Double) As Boolean
    Dim a As Long, b As Long, c As Long, d As Long
    a = Int(x - r): b = Int(x + r): c = Int(y - r) * 64: d = Int(y + r) * 64
    FreeAt = (walls(a + c) Or walls(a + d) Or walls(b + c) Or walls(b + d)) = 0
End Function

Private Function Sight(ByVal x As Double, ByVal y As Double, ByVal dx As Double, ByVal dy As Double) As Boolean
    Dim i As Long, n As Long
    n = 1 + Int((Abs(dx) + Abs(dy)) * 6)
    dx = dx / n: dy = dy / n
    For i = 1 To n - 1
        x = x + dx: y = y + dy
        If walls(Int(x) + Int(y) * 64) <> 0 Then Exit Function
    Next
    Sight = True
End Function

Private Function Facing() As Long
    Dim i As Long, m As Long, t As Long
    For i = 1 To 16
        m = CellId(px + vx * (i * 0.1), py + vy * (i * 0.1))
        t = walls(m)
        If t > 0 Then
            If t >= 10 And t <= 13 Then Facing = m
            Exit Function
        End If
    Next
End Function

Private Sub UseDoor()
    Dim m As Long
    m = Facing()
    If m = 0 Then Exit Sub
    Select Case walls(m)
    Case 11
        If Not card Then Notify "LOCKED  /  FIND CARD IN COOLANT": Exit Sub
        Notify "CARD ACCEPTED"
    Case 12
        stash = True: Notify "SECRET ARMORY FOUND", 2.4
    Case 13
        If nFinal > 0 Then
            Notify "EVAC LOCKED  /  HOSTILES " & nFinal
        Else
            mode = 2: Sfx 3
        End If
        Exit Sub
    End Select
    gateKind = walls(m): gateCell = m: liftTime = 0.36
    walls(m) = 0: Sfx 3
End Sub

Private Sub Damage(ByVal power As Long)
    If mode <> 0 Or redTime > 0.19 Then Exit Sub
    health = cap(health - power, 0, 100): redTime = 0.33: shake = 0.18
    If health = 0 Then mode = 1
End Sub
Private Sub Pickup(ByVal i As Long)
    With items(i)
        Select Case .kind
        Case 3
            If health = 100 Then Exit Sub
            Notify "MEDKIT   +" & cap(100 - health, 0, 35): health = cap(health + 35, 0, 100)
        Case 4
            If ammo(1) = 180 Then Exit Sub
            Notify "PISTOL   +" & cap(180 - ammo(1), 0, 24): ammo(1) = cap(ammo(1) + 24, 0, 180)
        Case 5
            card = True: Notify "GOLD CARD  /  USE WEST GATE", 3
        Case 6
            If ammo(2) = 60 Then Exit Sub
            Notify "SHELLS   +" & cap(60 - ammo(2), 0, 8): ammo(2) = cap(ammo(2) + 8, 0, 60)
        Case Else
            Exit Sub
        End Select
        greenTime = 0.21: .kind = 0
    End With
End Sub

Private Sub Burst(ByVal x As Double, ByVal y As Double, ByVal robot As Boolean, ByVal amount As Long)
    Dim i As Long, a As Double, sp As Double
    For i = 1 To 90
        If sparks(i).ttl <= 0 Then
            With sparks(i)
                .x = x: .y = y: .height = 0.6
                a = Rnd * 6.28: sp = 0.3 + Rnd * 1.6
                .dx = Cos(a) * sp: .dy = Sin(a) * sp
                .vz = Rnd * 2.2: .ttl = Rnd * 0.28 + 0.13
                If robot Then .col = IIf(i Mod 2, ICE, WARM) Else .col = IIf(i Mod 2, &HF33B1A, &H9F1A0C)
            End With
            amount = amount - 1
            If amount = 0 Then Exit Sub
        End If
    Next
End Sub
Private Sub HurtMob(ByVal i As Long, ByVal power As Long)
    With items(i)
        .life = .life - power: .awake = True: .pain = 0.11: hitTime = 0.12
        If .life <= 0 Then
            .death = 0.001: nKills = nKills + 1
            If .sector = 9 Then
                nFinal = nFinal - 1
                If nFinal = 0 Then Notify "BAY CLEAR  /  REACH EXIT", 3
            End If
            Burst .x, .y, .kind = 2, 19
        Else
            Burst .x, .y, .kind = 2, 6
        End If
    End With
End Sub
Private Sub Shoot()
    Dim k As Long, j As Long, i As Long, target As Long, lo As Long, hi As Long
    Dim xx As Double, yy As Double, a As Double, f As Double, s As Double, nearest As Double
    Dim cnt(1 To 200) As Long, power As Long
    If fireTime > 0 Or gunDip > 0.12 Then Exit Sub
    If ammo(gun) <= 0 Then
        If ammo(3 - gun) > 0 Then
            gun = 3 - gun: gunDip = 0.23
        Else
            Notify "EMPTY  /  EMERGENCY CLIP CHARGING", 0.8
        End If
        Exit Sub
    End If
    ammo(gun) = ammo(gun) - 1: flash = 0.115: Sfx gun
    If gun = 1 Then
        fireTime = 0.29: lo = 0: hi = 0
    Else
        fireTime = 0.79: lo = -4: hi = 4
    End If
    For k = lo To hi
        a = k * 0.022: nearest = 16: target = 0
        For j = 1 To nEnemy
            With items(j)
                If .life > 0 Then
                    xx = .x - px: yy = .y - py
                    f = xx * vx + yy * vy
                    If f > 0 And f < nearest Then
                        s = Abs(yy * vx - xx * vy - a * f)
                        If s < 0.34 + 0.011 * f Then
                            If Sight(px, py, xx, yy) Then target = j: nearest = f
                        End If
                    End If
                End If
            End With
        Next
        If target > 0 Then cnt(target) = cnt(target) + 1
    Next
    For i = 1 To nEnemy
        If cnt(i) > 0 Then
            If gun = 1 Then power = 21 Else power = 13 * cnt(i)
            HurtMob i, power
        End If
    Next
End Sub

Private Sub Launch(ByVal x As Double, ByVal y As Double, ByVal dx As Double, ByVal dy As Double)
    Dim i As Long
    For i = 1 To 40
        If shots(i).ttl <= 0 Then
            With shots(i)
                .ttl = 4: .x = x: .y = y: .dx = dx * 3.65: .dy = dy * 3.65
            End With
            Exit Sub
        End If
    Next
End Sub

Private Sub UpdateActors(ByVal dt As Double)
    Dim i As Long, j As Long, dx As Double, dy As Double, d As Double, stepD As Double
    Dim see As Boolean, walk As Boolean, ax As Double, ay As Double, sep As Double
    For i = 1 To nItems
        With items(i)
            If .kind = 0 Or .kind = 11 Then GoTo nextItem
            If .death > 0 Then .death = .death + dt: GoTo nextItem
            dx = px - .x: dy = py - .y: d = dx * dx + dy * dy
            If i > nEnemy Then
                If d < 0.49 Then Pickup i
                GoTo nextItem
            End If
            If d > 169 Then GoTo nextItem
            .pain = .pain - dt: .rush = .rush - dt
            see = Sight(.x, .y, dx, dy)
            If see Then
                If d < 94 Or flash > 0 Or .sector = 9 Then .awake = True
                .lastX = px: .lastY = py
            End If
            If Not .awake Then GoTo nextItem
            If Not see Then dx = .lastX - .x: dy = .lastY - .y: d = dx * dx + dy * dy
            If d < 0.003 Then GoTo nextItem
            d = Sqr(d): dx = dx / d: dy = dy / d
            .wait = .wait - dt
            If .kind = 1 Then
                If d < 1.18 And see And .wait <= 0 And .pain < 0 Then
                    .wait = 1.16: .rush = 0.29: Sfx 4: Damage 9
                End If
                walk = (d > 0.95 Or Not see): stepD = dt * 1.13
            Else
                If see And .wait <= 0 And .pain < 0 Then
                    .wait = 2.15 + Rnd * 0.85: .rush = 0.2
                    Launch .x, .y, dx, dy
                End If
                walk = (d > 5.2 Or Not see): stepD = dt * 0.69
            End If
            If walk And .pain < 0 Then
                For j = 1 To nEnemy
                    If j <> i And items(j).life > 0 Then
                        ax = .x - items(j).x: ay = .y - items(j).y
                        sep = ax * ax + ay * ay
                        If sep < 0.48 Then
                            dx = dx + ax * (0.48 - sep) * 7
                            dy = dy + ay * (0.48 - sep) * 7
                        End If
                    End If
                Next
                If FreeAt(.x + stepD * dx, .y, 0.2) Then .x = .x + stepD * dx
                If FreeAt(.x, .y + stepD * dy, 0.2) Then .y = .y + stepD * dy
                .gait = .gait + stepD * 8
            End If
        End With
nextItem:
    Next
    For i = 1 To 40
        With shots(i)
            If .ttl > 0 Then
                .ttl = .ttl - dt: .x = .x + .dx * dt: .y = .y + .dy * dt
                If walls(CellId(.x, .y)) Then
                    .ttl = 0
                ElseIf (.x - px) ^ 2 + (.y - py) ^ 2 < 0.099 Then
                    .ttl = 0: Damage 8
                End If
            End If
        End With
    Next
    For i = 1 To 90
        With sparks(i)
            If .ttl > 0 Then
                .ttl = .ttl - dt: .x = .x + .dx * dt: .y = .y + .dy * dt
                .height = .height + .vz * dt: .vz = .vz - 8 * dt
            End If
        End With
    Next
End Sub

Private Function Walkable(ByVal x As Double, ByVal y As Double) As Boolean
    Dim i As Long, dx As Double, dy As Double
    If Not FreeAt(x, y, 0.21) Then Exit Function
    For i = 1 To nEnemy
        If items(i).life > 0 Then
            dx = items(i).x - x: dy = items(i).y - y
            If dx * dx + dy * dy < 0.31 Then Exit Function
        End If
    Next
    Walkable = True
End Function
Private Sub Tick(ByVal dt As Double)
    Dim d As Double, rate As Double, dx As Double, dy As Double, m As Long, speed As Double
    If Not firstInput Or mode <> 0 Or paused Or mapOn Then Exit Sub
    elapsed = elapsed + dt
    If liftTime > 0 Then liftTime = liftTime - dt
    flash = flash - dt: fireTime = fireTime - dt: gunDip = gunDip - dt
    hitTime = hitTime - dt: msgTime = msgTime - dt: shake = shake - dt
    redTime = redTime - dt: greenTime = greenTime - dt
    rate = 1 - Exp(-dt * 18)
    yaw = yaw + (turn - yaw) * rate
    ang = ang + yaw * dt * 2.14
    vx = Cos(ang): vy = Sin(ang)
    fwd = fwd + (moveF - fwd) * rate: strafe = strafe + (moveS - strafe) * rate
    speed = Sqr(fwd * fwd + strafe * strafe)
    d = 2.23 * dt
    If runFast Then d = d * 1.62
    If speed > 1 Then d = d / speed
    dx = d * (fwd * vx - strafe * vy): dy = d * (fwd * vy + strafe * vx)
    If Walkable(px + dx, py) Then px = px + dx
    If Walkable(px, py + dy) Then py = py + dy
    pace = pace + (speed - pace) * rate: bob = bob + d * speed * 5.3
    If firing Then Shoot
    If ammo(1) + ammo(2) = 0 Then
        dryTime = dryTime + dt
        If dryTime >= 3 Then ammo(1) = 8: gun = 1: dryTime = 0: Notify "EMERGENCY CLIP   +8"
    Else
        dryTime = 0
    End If
    m = CellId(px, py)
    If flr(m) = 99072 Then
        toxin = toxin - dt
        If toxin <= 0 Then Damage 4: toxin = 0.72: Notify "TOXIC SPILL", 0.72
    End If
    If zone(m) > 0 Then stage = zone(m)
    UpdateActors dt
End Sub


Private Sub Project(ByVal id As Long, ByVal x As Double, ByVal y As Double, ByRef count As Long)
    Dim d As Double, j As Long
    x = x - px: y = y - py
    d = x * vx + y * vy
    If d < 0.13 Or d > 21 Then Exit Sub
    If Abs(y * vx - x * vy) > 0.83 * d + 0.86 Then Exit Sub
    count = count + 1: j = count
    Do While j > 1
        If depths(j - 1) >= d Then Exit Do
        depths(j) = depths(j - 1): drawOrder(j) = drawOrder(j - 1)
        j = j - 1
    Loop
    depths(j) = d: drawOrder(j) = id
End Sub

Private Sub SoftShadow(ByVal x As Long, ByVal y As Long, ByVal size As Long, ByVal d As Double)
    Dim i As Long, k As Long, t As Long, r As Long, n As Long, radius As Long, c As Long
    r = 1 + size \ 17
    If y - r > 175 Or y + r < 0 Then Exit Sub
    For k = -r To r
        If y + k >= 0 And y + k < 176 Then
            radius = size * 0.39 * Sqr(1 - k * k / (r * r))
            t = (y + k) * 320
            For i = cap(x - radius, 0, 320) To cap(x + radius, -1, 319)
                If d < zbuf(i) Then
                    c = pix(t + i): pix(t + i) = (c And &HFEFEFE) \ 2
                End If
            Next
        End If
    Next
End Sub
Private Sub DrawActors()
    Dim count As Long, j As Long, i As Long, id As Long, cx As Long, foot As Long, size As Long
    Dim m As Long, l As Long, h As Long, w As Long, k As Long, y As Long, x As Long, f As Long
    Dim d As Double, s As Double, dx As Double, dy As Double, ratio As Double, flip As Boolean
    For i = 1 To nItems
        With items(i)
            If .kind > 0 Then Project i, .x, .y, count
        End With
    Next
    For i = 1 To 40
        If shots(i).ttl > 0 Then Project -i, shots(i).x, shots(i).y, count
    Next
    For j = 1 To count
        i = drawOrder(j): d = depths(j): s = focal / d
        If i < 0 Then
            cx = 160 + ((shots(-i).y - py) * vx - (shots(-i).x - px) * vy) * s
            size = s * 0.21 + 2
            DrawSprite 10, cx, midY + size \ 2, size, size, d, 7936
        Else
            With items(i)
                id = .kind
                cx = 160 + ((.y - py) * vx - (.x - px) * vy) * s
                foot = midY + 129 / d
                m = CellId(.x, .y)
                l = cap(lum(m) + 4 + bright - 1.24 * d, 8, 30)
                If id <= 2 Then
                    size = Int(219 / d)
                    w = size: h = size
                    If .death > 0 Then
                        If .death > 0.37 Then
                            id = id + 12: h = size * 0.76: l = l * 0.69
                        Else
                            h = size * (1 - 2.2 * .death)
                            w = size * (1 + 0.36 * .death)
                            cx = cx + size * .death * 0.13
                            l = l * (1.14 - .death)
                        End If
                    Else
                        h = h + size * (0.012 * Sin(elapsed * 4 + i) + 0.029 * Abs(Sin(.gait)))
                        cx = cx + size * 0.023 * Sin(.gait)
                        If .rush > 0 Then
                            h = h + size * .rush * 0.51: w = w + size * .rush * 0.5
                            l = 28
                            If id = 1 Then id = 12 Else id = 15
                        End If
                        If .pain > 0 Then l = 31: cx = cx + size * 0.033
                    End If
                    flip = (id = 1 And Sin(.gait) < 0)
                    SoftShadow cx, foot - 1, size, d
                    DrawSprite id, cx, foot, w, h, d, cap(l, 4, 31) * 256, flip
                    If .rush > 0.08 And id = 15 And .death = 0 Then
                        DrawSprite 10, cx - w * 0.22, foot - h * 0.55, w * 0.23, w * 0.23, d, 7936
                    End If
                Else
                    size = 0.4 * s
                    If id = 11 Then size = 0.78 * s
                    If id = 5 Then size = 0.58 * s
                    SoftShadow cx, foot, size, d
                    If id <> 11 Then
                        l = 26
                        foot = foot - (2 + Sin(elapsed * 3 + i)) * s * 0.025
                    End If
                    DrawSprite id, cx, foot, size, size, d, l * 256
                End If
            End With
        End If
    Next
    For i = 1 To 90
        With sparks(i)
            If .ttl > 0 Then
                dx = .x - px: dy = .y - py
                d = dx * vx + dy * vy
                If d > 0.2 Then
                    x = 160 + (dy * vx - dx * vy) * focal / d
                    y = midY + (129 - .height * focal) / d
                    If x > 0 And x < 319 And y > 0 And y < 175 Then
                        If zbuf(x) > d Then
                            k = y * 320 + x: pix(k) = .col
                            If d < 4 Then pix(k + 1) = .col: pix(k + 320) = .col
                        End If
                    End If
                End If
            End If
        End With
    Next
End Sub

Private Sub ViewGun()
    Dim x As Long, y As Long, size As Long, w As Long, recoil As Double, f As Long, l As Long
    x = 160 + Sin(bob) * 5.3 * pace
    y = 176 + Abs(Cos(bob)) * 4.2 * pace + Sin(elapsed * 2.4) * 0.65
    If gunDip > 0 Then y = y + 34 * Sin(gunDip * 13.66)
    If gun = 1 Then
        recoil = fireTime / 0.29: size = 73: w = 62
        If recoil > 0 Then y = y + 9 * recoil * recoil
    Else
        recoil = fireTime / 0.79: size = 81: w = 74
        If recoil > 0.73 Then
            y = y + 12 * (recoil - 0.73) / 0.27
        ElseIf recoil > 0 Then
            y = y + 18 * Sin(recoil / 0.73 * PI)
            x = x + 7 * Sin(recoil / 0.73 * PI)
        End If
    End If
    If flash > 0 Then
        f = 21 + 23 * flash / 0.115 + (gun - 1) * 17
        DrawSprite 9, x, y - size + f \ 2 + 1, f, f, 0, 7936, (flash > 0.06)
    End If
    l = 21 + bright
    DrawSprite 6 + gun, x, y, w, size, 0, cap(l, 16, 31) * 256
End Sub

Private Sub TintFrame()
    Dim i As Long, c As Long, v As Long, t As Long
    If redTime > 0 Then
        t = 65536 * CLng(290 * redTime)
        For i = 0 To 56319
            c = pix(i): pix(i) = ((c And &HFEFEFE) \ 2) + t
        Next
    ElseIf greenTime > 0 Then
        For i = 0 To 56319
            If i < 1280 Or i >= 55040 Or (i Mod 320) < 4 Or (i Mod 320) > 315 Then
                pix(i) = (pix(i) And &HFEFEFE) \ 2 + &H4C8351
            End If
        Next
    End If
End Sub

Private Sub DrawWorld()
    Dim k As Long
    midY = 83 + Sin(bob * 2) * pace * 1.3
    If shake > 0 Then midY = midY + Sin(shake * 76) * 4
    pulse = Sin(elapsed * 5.5) * 2 - 1
    If Sin(elapsed * 18) > 0.94 Then pulse = -6
    bright = 0
    If flash > 0 Then bright = 2 + flash * 67: midY = midY + 3
    k = Int(elapsed * 4) Mod 5
    If k > 0 Then k = k + 1
    acid = 99072 + k * 4096&
    Surfaces
    Cast
    DrawActors
    ViewGun
    TintFrame
End Sub


Private Sub Box(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal c As Long)
    Dim i As Long, j As Long, a As Long
    For j = y To y + h - 1
        a = j * 320 + x
        For i = a To a + w - 1
            pix(i) = c
        Next
    Next
End Sub
Private Sub Txt(ByVal text As String, ByVal x As Long, ByVal y As Long, ByVal c As Long, Optional ByVal mag As Long = 1)
    Dim i As Long, j As Long, k As Long, a As Long, bits As Long, p As Long
    For i = 1 To Len(text)
        a = Asc(Mid$(text, i, 1))
        For j = 0 To 6
            bits = glyph(a, j)
            If bits > 0 Then
                p = (y + mag * j) * 320 + x
                For k = 0 To 4
                    If (bits And maskBit(k)) <> 0 Then
                        If mag = 1 Then
                            pix(p + k) = c
                        Else
                            Box x + k * mag, y + j * mag, mag, mag, c
                        End If
                    End If
                Next
            End If
        Next
        x = x + 6 * mag
    Next
End Sub
Private Sub Center(ByVal text As String, ByVal y As Long, ByVal c As Long, Optional ByVal mag As Long = 1)
    Txt text, 160 - Len(text) * 3 * mag, y, c, mag
End Sub


Private Sub BuildStrip()
    Dim i As Long, p As Long
    For i = 0 To 17293
        p = 426752 + i * 3
        ui(i) = art(p) * 65536 + art(p + 1) * 256& + art(p + 2)
    Next
End Sub
Private Sub BigNum(ByVal str As String, ByVal cx As Long)
    Dim i As Long, j As Long, x As Long, y As Long, p As Long, t As Long, dx As Long
    dx = cx - (Len(str) * 13) \ 2
    For i = 1 To Len(str)
        j = Asc(Mid$(str, i, 1)) - 48
        If j < 0 Then j = 10
        p = 14720 + j * 234&
        For y = 170 To 187
            t = y * 320 + dx
            For x = 0 To 12
                If ui(p) <> &HFF00FF Then pix(t + x) = ui(p)
                p = p + 1
            Next
        Next
        dx = dx + 13
    Next
End Sub
Private Sub Bar()
    Dim i As Long, j As Long, x As Long, y As Long, c As Long, p As Long, s As Long, face As Long, tip As String
    For i = 0 To 10879
        pix(53120 + i) = ui(i)
    Next
    If health <= 58 Then face = 2
    If redTime > 0.02 Or flash > 0 Or (elapsed * 10 Mod 48) > 43 Then face = 1
    If health <= 0 Then face = 3
    p = 10880 + face * 960
    For y = 168 To 197
        s = 320 * y + 144
        For x = 0 To 31
            pix(s + x) = ui(p)
            p = p + 1
        Next
    Next
    BigNum CStr(ammo(gun)), 23
    BigNum CStr(health) & "%", 76
    BigNum Format$(nKills, "00"), 204
    For i = 1 To 2
        x = 110 + (i - 1) * 15
        Box x, 172, 12, 14, IIf(gun = i, &H512B13, &H1D1B1D)
        Txt CStr(i), x + 3, 175, IIf(gun = i, &HFFDE62, &H807B73)
        Txt Format$(ammo(i), "000"), 294, 173 + (i - 1) * 12, IIf(gun = i, &HFFE17B, PAPER)
    Next
    If card Then
        Box 235, 173, 19, 11, WARM: Box 235, 175, 19, 3, &H141716
        Box 237, 180, 5, 3, PAPER
    Else
        Txt "--", 239, 175, &H8B8376
    End If
    If mode <> 0 Or paused Or mapOn Then Exit Sub
    c = IIf(hitTime > 0, ALERT, PAPER)
    Box 154, midY, 4, 1, c: Box 163, midY, 4, 1, c
    Box 160, midY - 6, 1, 4, c: Box 160, midY + 3, 1, 4, c
    Box 5, 5, Len(zones(stage)) * 6 + 12, 13, &H0D1116
    Box 5, 5, 2, 13, ALERT: Txt zones(stage), 12, 8, PAPER
    If showFPS Then
        Box 264, 5, 51, 13, &H0D1116
        Txt CStr(gameFPS) & " FPS", 269, 8, ICE
    End If
    If msgTime > 0 Then
        Box 156 - Len(msg) * 3, 22, Len(msg) * 6 + 8, 12, &H0D1116
        Center msg, 25, WARM
    End If
    Select Case walls(Facing())
        Case 10: tip = "[E] OPEN"
        Case 11: tip = IIf(card, "[E] UNLOCK", "GOLD CARD REQUIRED")
        Case 12: tip = "[E] INSPECT"
        Case 13: tip = "[E] EVACUATE"
    End Select
    If Not firstInput Then tip = "WASD MOVE   /   TAB MAP   /   M MOUSE"
    If Len(tip) > 0 Then
        Box 156 - Len(tip) * 3, 147, Len(tip) * 6 + 8, 13, &H0D1116
        Center tip, 150, PAPER
    End If
End Sub

Private Function GoalText() As String
    If Not card Then
        GoalText = "FIND GOLD CARD IN COOLANT"
        If stage = 3 Then GoalText = "TAKE SOUTH DOOR TO WASTE"
    ElseIf walls(26 + 27 * 64) = 11 Then
        GoalText = "UNLOCK NORTH GATE IN FREIGHT HALL"
    ElseIf nFinal > 0 Then
        GoalText = "CLEAR EVAC BAY  /  " & nFinal & " LEFT"
    Else
        GoalText = "USE THE GREEN EXIT IN EVAC BAY"
    End If
End Function

Private Sub DeckMap()
    Dim x As Long, y As Long, q As Long, c As Long, i As Long, k As Long
    Box 0, 0, 320, 166, &H080C10
    Box 8, 6, 132, 132, &H273239
    Box 9, 7, 130, 130, &H10151B
    For y = 0 To 63
        For x = 0 To 63
            q = x + y * 64
            c = 0
            If walls(q) = 0 Then
                c = &H686966
                If flr(q) = 99072 Then c = &H569841
                If zone(q) = 10 And Not stash Then c = 0
            ElseIf walls(q) = 10 Then
                c = ICE
            ElseIf walls(q) = 11 Then
                c = WARM
            ElseIf walls(q) = 13 Then
                c = NICE
            End If
            If c Then Box 10 + 2 * x, 8 + 2 * y, 2, 2, c
        Next
    Next
    If Not card Then Box 106, 46, 6, 6, WARM
    Box 131, 21, 5, 5, NICE
    x = 10 + px * 2: y = 8 + py * 2
    Box x - 2, y - 2, 5, 5, ALERT
    For i = 1 To 6
        Box x + i * vx, y + i * vy, 2, 2, PAPER
    Next
    Txt "DECK 01", 152, 10, PAPER, 2
    Txt zones(stage), 152, 31, WARM
    Txt "+ YOU", 152, 51, ALERT
    Txt "+ DOOR", 152, 63, ICE
    Txt "+ CARD / LOCK", 152, 75, WARM
    Txt "+ EXIT", 152, 87, NICE
    Txt "KILLS " & nKills & "/" & nEnemy, 152, 105, PAPER
    Txt "SECRET " & IIf(stash, "1/1", "0/1"), 152, 117, PAPER
    Txt "[TAB] BACK", 238, 129, ICE
    Box 7, 143, 306, 17, &H232529
    Center GoalText(), 148, WARM
End Sub
Private Sub Shade()
    Dim i As Long
    For i = 0 To 53119
        pix(i) = (pix(i) And &HFCFCFC) \ 4
    Next
End Sub
Private Sub Overlay()
    Dim a As String, c As Long, minutes As Long, seconds As Long
    If mode <> 0 Then
        Shade
        If mode = 1 Then
            a = "SIGNAL LOST": c = ALERT
        Else
            a = "EVAC COMPLETE": c = NICE
        End If
        minutes = Int(elapsed / 60): seconds = Int(elapsed) Mod 60
        Center "HELL STATION   /   DECK 01", 24, PAPER
        Center a, 43, c, 3
        Center "KILLS " & nKills & "/" & nEnemy & "    SECRET " & IIf(stash, "1", "0") & "/1", 82, PAPER
        Center "TIME   " & Format$(minutes, "00") & ":" & Format$(seconds, "00"), 97, WARM
        Center "[R] RESTART     [ESC] MENU", 131, ICE
    ElseIf paused Then
        Shade
        Center "PAUSED", 19, ALERT, 3
        Center GoalText(), 52, WARM
        Center "[ENTER] RESUME     [R] RESTART", 75, PAPER
        Center "[ESC] BACK TO MENU", 89, PAPER
        Center "[M] MOUSE  " & IIf(mouseOn, "ON", "OFF") & "     [F] SOUND  " & IIf(soundOn, "ON", "OFF"), 113, ICE
        Center "WASD MOVE   CTRL FIRE   E USE   1/2 GUN", 140, PAPER
    ElseIf mapOn Then
        DeckMap
    End If
End Sub
Private Sub Frame()
    DrawWorld
    Bar
    If mode <> 0 Or paused Or mapOn Then Overlay
    Present
End Sub

Private Sub HintRow(ByVal y As Long, ByVal keys As String, ByVal action As String)
    Txt keys, 36, y, WARM
    Txt action, 151, y, PAPER
End Sub
Private Sub DrawGuide()
    DrawWorld
    Shade
    Box 22, 7, 276, 186, &H0C1015
    Box 22, 7, 276, 2, ALERT
    Box 22, 9, 276, 24, &H241B1B
    Txt "CONTROLS", 35, 14, ALERT, 2
    Txt "HELL STATION  /  01", 173, 18, PAPER
    HintRow 40, "WASD", "MOVE AND STRAFE"
    HintRow 51, "LEFT / RIGHT", "TURN"
    HintRow 62, "M", "TOGGLE MOUSE AIM"
    HintRow 73, "CTRL / CLICK", "FIRE"
    HintRow 84, "1 / 2", "PISTOL / SHOTGUN"
    HintRow 95, "SHIFT / E", "SPRINT / USE"
    HintRow 106, "TAB", "MAP AND OBJECTIVE"
    HintRow 117, "F / F3", "SOUND / FPS"
    HintRow 128, "ESC / ENTER", "PAUSE / RESUME"
    HintRow 139, "R / ESC TWICE", "RESTART / MAIN MENU"
    Box 32, 152, 256, 1, &H484241
    Center "FIND THE GOLD CARD. CLEAR THE EVAC BAY.", 158, NICE
    Center "[CLICK OR ESC]  BACK", 177, ICE
End Sub

Private Sub ShowGuide()
    Dim released As Boolean, start As Double
    ResetGame
    DrawGuide
    start = ClockSec
    Do
        DoEvents
        If IsWindow(panel) = 0 Or ClockSec - start > 240 Then Exit Do
        If GetForegroundWindow() = root Then
            If Not Held(1) Then released = True
            If (released And Held(1)) Or Held(27) Or Held(13) Then Exit Do
        End If
        Present
        Sleep 32
    Loop
End Sub

Public Sub GameControls()
    StartStation True
End Sub
Public Sub PlayGame()
    StartStation False
End Sub
Public Sub ExitStation()
    If Not inGame Then ThisWorkbook.Close
End Sub


'The moving door leaf only covers the upper part of its column.
Private Sub GateColumn(ByVal x As Long, ByVal d As Double, ByVal rx As Double, ByVal ry As Double, ByVal side As Long)
    Dim u As Double, v As Double, w As Double, frac As Double, dv As Double
    Dim tx As Long, s As Long, a As Long, b As Long, y As Long, p As Long
    If d < 0.12 Then Exit Sub
    If side = 0 Then u = py + d * ry Else u = px + d * rx
    tx = Int((u - Int(u)) * 64)
    If (side = 0 And rx < 0) Or (side = 1 And ry > 0) Then tx = 63 - tx
    w = wallh / d
    frac = liftTime / 0.36
    a = cap(Int(midY - w * 0.5 + 0.5), 0, 166)
    b = cap(Int(midY + w * (frac - 0.5) - 0.5), -1, 165)
    dv = 64 / w
    v = (a - midY + 0.5) * dv + 96 - 64 * frac
    p = 768 + 4096& * gateKind + tx
    s = 320& * a + x
    For y = a To b
        pix(s) = paint(5120 + art(p + (Int(v) And 63) * 64))
        s = s + 320: v = v + dv
    Next
    gateTop(x) = b: gateDepth(x) = d
End Sub

Private Function Held(ByVal key As Long) As Boolean
    Held = GetAsyncKeyState(key) < 0
End Function
Private Function Tap(ByVal key As Long) As Boolean
    Dim pressed As Boolean
    pressed = Held(key)
    Tap = pressed And Not wasKey(key)
    wasKey(key) = pressed
End Function
Private Sub MouseAim()
    Dim p As VPoint, dx As Long
    If mouseOn And Not paused And Not mapOn And mode = 0 Then
        mouseHome.x = ox + dw \ 2: mouseHome.y = oy + dh \ 2
        ClientToScreen panel, mouseHome
        GetCursorPos p
        If priorMouse Then
            dx = p.x - mouseHome.x
            If Abs(dx) < 340 Then
                ang = ang + dx * 0.0038
                If Abs(dx) > 2 Then firstInput = True
            End If
        End If
        SetCursorPos mouseHome.x, mouseHome.y
        SetCursor 0
        priorMouse = True
    Else
        FreeMouse
    End If
End Sub
Private Sub FreeMouse()
    If priorMouse Then SetCursor LoadCursorA(0, 32512)
    priorMouse = False
End Sub
Private Sub Poll()
    Dim escKey As Boolean, restart As Boolean, resumeKey As Boolean, tabKey As Boolean, swap As Long, useKey As Boolean
    escKey = Tap(27): resumeKey = Tap(13): restart = Tap(82): tabKey = Tap(9)
    useKey = Tap(69)
    If Tap(77) Then mouseOn = Not mouseOn: Notify "MOUSE " & IIf(mouseOn, "ON", "OFF"), 1
    If Tap(70) Then
        soundOn = Not soundOn
        If Not soundOn Then PlaySoundA ByVal CLngPtr(0), 0, 0
        Notify "SOUND " & IIf(soundOn, "ON", "OFF"), 1
    End If
    If Tap(114) Then showFPS = Not showFPS
    If restart Then
        ResetGame
        Exit Sub
    End If
    If mode <> 0 Then
        If escKey Then isEnding = True
    ElseIf paused Then
        If escKey Then isEnding = True
        If resumeKey Then paused = False
    ElseIf mapOn Then
        If escKey Or tabKey Then mapOn = False
    ElseIf escKey Then
        paused = True
    ElseIf tabKey Then
        mapOn = True
    Else
        moveF = CLng(Held(83)) - CLng(Held(87))
        moveS = CLng(Held(65)) - CLng(Held(68))
        turn = CLng(Held(37)) - CLng(Held(39))
        firing = Held(17) Or Held(1)
        runFast = Held(16)
        If Held(49) Then swap = 1
        If Held(50) Then swap = 2
        If swap > 0 And swap <> gun Then gun = swap: gunDip = 0.23
        If moveF <> 0 Or moveS <> 0 Or turn <> 0 Or firing Or useKey Then firstInput = True
        If useKey Then UseDoor
    End If
    MouseAim
End Sub

Private Sub RunLoop()
    Dim prev As Double, sec As Double, dt As Double, n As Long, base As Double
    Dim focused As Boolean, idle As Double, lastUI As Double, hadFocus As Boolean
    Dim remain As Double, stepTime As Double, bounds As WinRect
    isEnding = False: priorMouse = False: mouseOn = False: showFPS = False: gameFPS = 0
    Erase wasKey
    ResetGame
    Frame
    prev = ClockSec: base = prev: lastUI = prev
    Do
        DoEvents
        If IsWindow(panel) = 0 Then Exit Do
        focused = (GetForegroundWindow() = root And IsIconic(root) = 0)
        sec = ClockSec
        dt = sec - prev: prev = sec
        If dt < 0 Then dt = 0
        If dt > 0.1 Then dt = 0.1
        If Not focused Then
            If hadFocus Then
                paused = True: mapOn = False: hadFocus = False
                FreeMouse
                Frame
            End If
            If idle = 0 Then idle = sec
            If sec - idle > 600 Then Exit Do
            Sleep 60
            base = sec: n = 0
        Else
            idle = 0: hadFocus = True
            If sec - lastUI > 0.35 Then
                lastUI = sec
                GetClientRect host, bounds
                If bounds.R > 250 And bounds.B > 185 Then
                    If bounds.R - 2 <> winW Or bounds.B - 26 <> winH Then
                        DropScreen
                        InitScreen
                        priorMouse = False
                    End If
                End If
            End If
            Poll
            If isEnding Then Exit Do
            remain = dt
            Do While remain > 0.000001
                stepTime = remain
                If stepTime > 0.025 Then stepTime = 0.025
                Tick stepTime
                remain = remain - stepTime
            Loop
            Frame
            n = n + 1
            If sec - base >= 1 Then
                gameFPS = CLng(n / (sec - base)): base = sec: n = 0
            End If
            If paused Or mapOn Or mode <> 0 Then
                Sleep 28
            ElseIf ClockSec - sec < 0.012 Then
                Sleep 1
            End If
        End If
    Loop
End Sub

Private Sub StartStation(ByVal helpOnly As Boolean)
    Dim oldInteractive As Boolean, oldCancel As Long, errorMessage As String, oldStatus As Variant
    If inGame Then Exit Sub
    On Error GoTo failed
    inGame = True
    oldInteractive = Application.Interactive
    oldCancel = Application.EnableCancelKey
    oldStatus = Application.StatusBar
    Application.StatusBar = "HELL STATION    /    WASD  MOVE      ARROWS  TURN      CTRL  FIRE      E  USE      TAB  MAP      ESC  PAUSE"
    LoadData
    Application.Interactive = False
    Application.EnableCancelKey = xlDisabled
    InitScreen
    If helpOnly Then ShowGuide Else RunLoop
clean:
    On Error Resume Next
    PlaySoundA ByVal CLngPtr(0), 0, 0
    FreeMouse
    DropScreen
    Application.Interactive = oldInteractive
    Application.EnableCancelKey = oldCancel
    Application.StatusBar = oldStatus
    inGame = False
    If Len(errorMessage) > 0 Then MsgBox errorMessage, vbExclamation, "HELL STATION"
    Exit Sub
failed:
    errorMessage = "Game stopped (" & Err.Number & ")  " & Err.Description
    Resume clean
End Sub
