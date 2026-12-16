Attribute VB_Name = "modGamesG"
' ===========================================================================
'  Tro choi lop hoc - Giai doan 3, dot 3: Thi dua, tu duy co macro
'   35. Keo co kien thuc (macro)   36. Trong cay, leo nui (khong macro)
'   37. Co on tap (macro)          38. Phong thoat hiem (macro)
'   39. Tim tu trong bang chu (macro)   40. Cong cu lop hoc (macro)
' ===========================================================================
Option Explicit

Private Function JoinCol(ByVal rows As Collection, ByVal c As Long) As String
    Dim r As Variant, s As String, first As Boolean
    first = True
    For Each r In rows
        If Not first Then s = s & CellSep()
        s = s & Replace(CellAt(r, c), CellSep(), " ")
        first = False
    Next r
    JoinCol = s
End Function

Private Function MacroBtn(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                          ByVal color As Long, ByVal txt As String, ByVal macroName As String, ByRef th As ThemeT, _
                          Optional ByVal size As Single = 0) As Shape
    Dim b As Shape
    If size = 0 Then size = FitFont(txt, w * 0.9, h, FS(20), 9)
    Set b = AddBox(s, x, y, w, h, color, txt, size, th.OnPrimary, th)
    LinkMacro b, macroName
    Set MacroBtn = b
End Function

' ---------------------------------------------------------------------------
'  35. KEO CO KIEN THUC
' ---------------------------------------------------------------------------
Public Function GenKeoCo(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, steps As Long, nameL As String, nameR As String
    Dim stepW As Single, cx As Single, ry As Single, shp As Shape, k As Long, b As Shape, q As Shape, a As Shape

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenKeoCo = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u h\u1ecfi."): Exit Function
    Next r
    nameL = Trim$(CStr(opts(2))): If Len(nameL) = 0 Then nameL = TX(U("\u0110\u1ed9i \u0110\u1ecf"), U("Red Team"))
    nameR = Trim$(CStr(opts(3))): If Len(nameR) = 0 Then nameR = TX(U("\u0110\u1ed9i Xanh"), U("Blue Team"))
    steps = CLng(Val(CStr(opts(4))))
    If steps < 3 Or steps > 10 Then GenKeoCo = U("T\u00f9y ch\u1ecdn S\u1ed1 b\u01b0\u1edbc \u0111\u1ec3 th\u1eafng ph\u1ea3i t\u1eeb 3 \u0111\u1ebfn 10."): Exit Function
    n = rows.Count
    AddIntroSlide title, TX(U("Hai \u0111\u1ed9i thi k\u00e9o co b\u1eb1ng ki\u1ebfn th\u1ee9c." & vbCr & "\u0110\u1ed9i n\u00e0o tr\u1ea3 l\u1eddi \u0111\u00fang, c\u00f4 b\u1ea5m n\u00fat c\u1ee7a \u0111\u1ed9i \u0111\u00f3: d\u00e2y k\u00e9o nh\u00edch v\u1ec1 ph\u00eda \u0111\u1ed9i." & vbCr & "K\u00e9o \u0111\u01b0\u1ee3c n\u00fat d\u00e2y qua v\u1ea1ch c\u1ee7a m\u00ecnh "), U("Two teams play tug of war with knowledge." & vbCr & "When a team answers correctly, the teacher clicks its button and the rope moves its way." & vbCr & "Pull the knot over your line ")) & steps & TX(U(" l\u1ea7n l\u00e0 th\u1eafng!"), U(" times to win!")), th

    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    s.Tags.Add "CLG_POS", "0"
    s.Tags.Add "CLG_STEPS", CStr(steps)
    s.Tags.Add "CLG_N", CStr(n)
    s.Tags.Add "CLG_QI", "0"
    s.Tags.Add "CLG_QS", JoinCol(rows, 0)
    s.Tags.Add "CLG_AS", JoinCol(rows, 1)
    s.Tags.Add "CLG_NAME_L", nameL
    s.Tags.Add "CLG_NAME_R", nameR
    s.Tags.Add "CLG_TXT_WIN", TX(U(" th\u1eafng r\u1ed3i!"), U(" wins!"))
    s.Tags.Add "CLG_TXT_Q", TX(U("C\u00e2u "), U("Question "))

    Set q = AddBox(s, SW * 0.04, SH * 0.13, SW * 0.92, SH * 0.2, th.Card, TX(U("C\u00e2u 1: "), U("Question 1: ")) & CellAt(rows(1), 0), FitFont(TX(U("C\u00e2u 1: "), U("Question 1: ")) & CellAt(rows(1), 0), SW * 0.88, SH * 0.2, FS(28), 11), th.Text, th, True, -1, th.Primary)
    q.Name = "CLG_Q"
    Set a = AddBox(s, SW * 0.2, SH * 0.34, SW * 0.6, SH * 0.1, th.Good, CellAt(rows(1), 1), FitFont(CellAt(rows(1), 1), SW * 0.56, SH * 0.1, FS(22), 10), th.OnPrimary, th)
    a.Name = "CLG_A"
    a.Visible = msoFalse

    ' San keo: vach giua, hai vach thang
    cx = SW / 2: ry = SH * 0.6
    If gCharOn Then stepW = (SW * 0.26) / steps Else stepW = (SW * 0.36) / steps
    s.Tags.Add "CLG_STEPW", CStr(stepW)
    Set shp = s.Shapes.AddLine(cx, SH * 0.47, cx, SH * 0.74)
    shp.Line.ForeColor.RGB = th.Text: shp.Line.Weight = 3: shp.Line.DashStyle = msoLineDash
    For k = -1 To 1 Step 2
        Set shp = s.Shapes.AddLine(cx + k * steps * stepW, SH * 0.49, cx + k * steps * stepW, SH * 0.72)
        shp.Line.ForeColor.RGB = IIf(k < 0, th.Bad, th.Primary): shp.Line.Weight = 5
    Next k
    ' Nhan vat: hai nhom hoc sinh keo day (ve truoc day de day nam tren tay)
    If gCharOn Then KeoCoKids s, ry, nameL, nameR, th
    ' Day + nut day + hai doi (di chuyen cung nhau)
    If gCharOn Then
        Set shp = s.Shapes.AddShape(msoShapeRectangle, SW * 0.02, ry - 4, SW * 0.96, 8)
    Else
        Set shp = s.Shapes.AddShape(msoShapeRectangle, SW * 0.17, ry - 4, SW * 0.66, 8)
    End If
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(161, 110, 60): shp.Line.Visible = msoFalse
    shp.Tags.Add "CLG_ROPE", "1": shp.Name = "CLG_Rope"
    Set shp = s.Shapes.AddShape(msoShapeOval, cx - SH * 0.025, ry - SH * 0.04, SH * 0.05, SH * 0.08)
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(229, 57, 53): shp.Line.ForeColor.RGB = RGB(255, 255, 255): shp.Line.Weight = 2
    shp.Tags.Add "CLG_ROPE", "1": shp.Name = "CLG_Knot"
    If Not gCharOn Then
        Set shp = AddBox(s, SW * 0.02, ry - SH * 0.07, SW * 0.15, SH * 0.14, th.Bad, nameL, FitFont(nameL, SW * 0.14, SH * 0.14, FS(22), 10), th.OnPrimary, th)
        shp.Tags.Add "CLG_ROPE", "1": shp.Name = "CLG_TeamL"
        Set shp = AddBox(s, SW * 0.83, ry - SH * 0.07, SW * 0.15, SH * 0.14, th.Primary, nameR, FitFont(nameR, SW * 0.14, SH * 0.14, FS(22), 10), th.OnPrimary, th)
        shp.Tags.Add "CLG_ROPE", "1": shp.Name = "CLG_TeamR"
    End If

    Set b = MacroBtn(s, SW * 0.02, SH * 0.8, SW * 0.24, SH * 0.1, th.Bad, U("\u25c4  ") & nameL & TX(U(" \u0111\u00fang"), U(" correct")), "CLG_KeoCoTrai", th)
    Set b = MacroBtn(s, SW * 0.74, SH * 0.8, SW * 0.24, SH * 0.1, th.Primary, nameR & TX(U(" \u0111\u00fang  \u25ba"), U(" correct \u25ba")), "CLG_KeoCoPhai", th)
    Set b = MacroBtn(s, SW * 0.28, SH * 0.82, SW * 0.14, SH * 0.08, th.Good, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), "CLG_KeoCoDapAn", th)
    Set b = MacroBtn(s, SW * 0.43, SH * 0.82, SW * 0.14, SH * 0.08, th.Accent, TX(U("C\u00e2u ti\u1ebfp"), U("Next question")), "CLG_KeoCoCau", th)
    Set b = MacroBtn(s, SW * 0.58, SH * 0.82, SW * 0.14, SH * 0.08, RGB(120, 120, 120), TX(U("Ch\u01a1i l\u1ea1i"), U("Play again")), "CLG_KeoCoLai", th)
    If gCharOn Then
        Set shp = AddBox(s, SW * 0.2, SH * 0.13, SW * 0.6, SH * 0.2, th.Good, TX(U("Th\u1eafng!"), U("Wins!")), FS(44), th.OnPrimary, th)
    Else
        Set shp = AddBox(s, SW * 0.2, SH * 0.3, SW * 0.6, SH * 0.22, th.Good, TX(U("Th\u1eafng!"), U("Wins!")), FS(44), th.OnPrimary, th)
    End If
    shp.Line.Visible = msoTrue: shp.Line.ForeColor.RGB = RGB(255, 255, 255): shp.Line.Weight = 6
    shp.Name = "CLG_WIN"
    shp.Visible = msoFalse
    AddEndSlide title, th
    GenKeoCo = ""
End Function

' Hai nhom hoc sinh keo co: nhom dang keo di chuyen theo day (CLG_ROPE),
' nhom mung / buon an san, hien khi co doi thang
Private Sub KeoCoKids(ByVal s As Slide, ByVal ry As Single, ByVal nameL As String, ByVal nameR As String, ByRef th As ThemeT)
    Dim h As Single, yF As Single, n As Long, g As Shape, shp As Shape, side As Long, x0 As Single, x1 As Single
    Dim col As Long, pre As String, nm As String
    h = SH * 0.26
    yF = ry + 0.49 * h
    n = gCharN: If n < 1 Then n = 3
    If n > 4 Then n = 4
    ' Nen dat
    Set shp = s.Shapes.AddShape(msoShapeRectangle, 0, yF - SH * 0.005, SW, SH * 0.06)
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(139, 195, 74): shp.Line.Visible = msoFalse
    shp.Name = "CLG_Ground"
    For side = 0 To 1
        If side = 0 Then
            col = TeamColor(0): pre = "CLG_KL_": nm = nameL
            x1 = SW * 0.21: x0 = x1 - SW * 0.065 * (n - 1)
        Else
            col = TeamColor(1): pre = "CLG_KR_": nm = nameR
            x0 = SW * 0.79: x1 = x0 + SW * 0.065 * (n - 1)
        End If
        Set g = DrawKidRow(s, x0, x1, yF, h, n, col, "PULL", IIf(side = 0, 1, -1), side * 5, pre & "PULL")
        KidTag s, pre & "PULL", "CLG_ROPE", "1"
        Set g = DrawKidRow(s, x0, x1, yF, h, n, col, "CHEER", IIf(side = 0, 1, -1), side * 5, pre & "WIN")
        KidShow s, pre & "WIN", False
        Set g = DrawKidRow(s, x0, x1, yF, h, n, col, "SAD", IIf(side = 0, 1, -1), side * 5, pre & "SAD")
        KidShow s, pre & "SAD", False
        ' Ten doi tren nen dat (dung yen)
        Set shp = AddBox(s, IIf(side = 0, SW * 0.02, SW * 0.68), yF + SH * 0.003, SW * 0.3, SH * 0.05, col, nm, FitFont(nm, SW * 0.28, SH * 0.05, FS(18), 9), RGB(255, 255, 255), th)
        shp.Name = IIf(side = 0, "CLG_TeamL", "CLG_TeamR")
    Next side
End Sub

' ---------------------------------------------------------------------------
'  36. TRONG CAY, LEO NUI (khong macro)
' ---------------------------------------------------------------------------
' Ve cay o muc k/n trong khung; tra ve nhom hinh
Private Function DrawTree(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                          ByVal k As Long, ByVal n As Long) As Shape
    Dim f As Single, trunkH As Single, cw As Single, names() As String, v As Variant, cnt As Long, shp As Shape, j As Long, gy As Single
    f = 0.18 + 0.82 * k / n
    gy = y + h * 0.92
    ReDim names(0 To 12)
    trunkH = h * 0.55 * f
    Set shp = s.Shapes.AddShape(msoShapeRectangle, x + w / 2 - w * 0.035 * (0.5 + f), gy - trunkH, w * 0.07 * (0.5 + f), trunkH)
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(121, 85, 72): shp.Line.Visible = msoFalse
    names(cnt) = shp.Name: cnt = cnt + 1
    cw = w * 0.85 * f
    Set shp = s.Shapes.AddShape(msoShapeOval, x + w / 2 - cw / 2, gy - trunkH - cw * 0.75, cw, cw * 0.9)
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(67, 160, 71): shp.Line.Visible = msoFalse
    names(cnt) = shp.Name: cnt = cnt + 1
    Set shp = s.Shapes.AddShape(msoShapeOval, x + w / 2 - cw * 0.35, gy - trunkH - cw * 0.95, cw * 0.7, cw * 0.6)
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(102, 187, 106): shp.Line.Visible = msoFalse
    names(cnt) = shp.Name: cnt = cnt + 1
    ' Qua chin khi cay da lon (tu nua chang)
    If k * 2 >= n Then
        For j = 0 To 4
            Set shp = s.Shapes.AddShape(msoShapeOval, x + w / 2 - cw * 0.32 + (j Mod 3) * cw * 0.28, gy - trunkH - cw * 0.62 + (j \ 3) * cw * 0.3 + (j Mod 2) * cw * 0.05, cw * 0.1, cw * 0.1)
            shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(229, 57, 53): shp.Line.Visible = msoFalse
            names(cnt) = shp.Name: cnt = cnt + 1
        Next j
    End If
    ReDim Preserve names(0 To cnt - 1)
    v = names
    Set DrawTree = s.Shapes.Range(v).Group
End Function

' Nguoi leo nui o muc k/n tren suon nui (nui ve rieng)
Private Function DrawClimber(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                             ByVal k As Long, ByVal n As Long, ByVal col As Long) As Shape
    Dim px As Single, py As Single, d As Single, a As Shape, b As Shape
    px = x + w * (0.12 + 0.38 * k / n)
    py = y + h * (0.92 - 0.8 * k / n)
    d = h * 0.07
    If gCharOn Then
        Set DrawClimber = DrawKid(s, px, py, h * 0.2, col, IIf(k >= n, "CHEER", "RUN"), 0, 1)
        Exit Function
    End If
    Set b = s.Shapes.AddShape(msoShapeRoundedRectangle, px - d * 0.35, py - d * 1.6, d * 0.7, d * 1.1)
    b.Fill.Solid: b.Fill.ForeColor.RGB = col: b.Line.Visible = msoFalse
    Set a = s.Shapes.AddShape(msoShapeOval, px - d * 0.35, py - d * 2.35, d * 0.7, d * 0.7)
    a.Fill.Solid: a.Fill.ForeColor.RGB = RGB(255, 204, 128): a.Line.Visible = msoFalse
    Set DrawClimber = s.Shapes.Range(Array(b.Name, a.Name)).Group
End Function

Private Sub DrawMountain(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single)
    Dim m As Shape, snow As Shape, flag As Shape, pole As Shape
    Set m = s.Shapes.AddShape(msoShapeIsoscelesTriangle, x, y + h * 0.08, w, h * 0.86)
    m.Fill.Solid: m.Fill.ForeColor.RGB = RGB(141, 110, 99): m.Line.Visible = msoFalse
    Set snow = s.Shapes.AddShape(msoShapeIsoscelesTriangle, x + w * 0.39, y + h * 0.08, w * 0.22, h * 0.19)
    snow.Fill.Solid: snow.Fill.ForeColor.RGB = RGB(255, 255, 255): snow.Line.Visible = msoFalse
    Set pole = s.Shapes.AddLine(x + w / 2, y + h * 0.09, x + w / 2, y - h * 0.04)
    pole.Line.ForeColor.RGB = RGB(66, 66, 66): pole.Line.Weight = 3
    Set flag = s.Shapes.AddShape(msoShapeIsoscelesTriangle, x + w / 2, y - h * 0.04, h * 0.08, h * 0.06)
    flag.Rotation = 90
    flag.Fill.Solid: flag.Fill.ForeColor.RGB = RGB(229, 57, 53): flag.Line.Visible = msoFalse
End Sub

Public Function GenTrongCay(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, q As String, a As String, mountain As Boolean
    Dim vx As Single, vy As Single, vw As Single, vh As Single, oldG As Shape, newG As Shape, ans As Shape, b As Shape, seq As Sequence, gr As Shape

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenTrongCay = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u h\u1ecfi."): Exit Function
    Next r
    n = rows.Count
    mountain = (InStr(1, Plain(CStr(opts(2))), "leo") > 0)
    AddIntroSlide title, IIf(mountain, TX(U("M\u1ed7i c\u00e2u tr\u1ea3 l\u1eddi \u0111\u00fang, nh\u00e0 leo n\u00fai l\u00ean cao th\u00eam m\u1ed9t \u0111o\u1ea1n." & vbCr & "Tr\u1ea3 l\u1eddi h\u1ebft c\u00e1c c\u00e2u \u0111\u1ec3 c\u1eafm c\u1edd tr\u00ean \u0111\u1ec9nh n\u00fai!"), U("Each right answer moves the climber higher." & vbCr & "Answer them all to plant the flag on the top!")), _
                             TX(U("M\u1ed7i c\u00e2u tr\u1ea3 l\u1eddi \u0111\u00fang, c\u00e2y l\u1edbn th\u00eam m\u1ed9t ch\u00fat." & vbCr & "Tr\u1ea3 l\u1eddi h\u1ebft c\u00e1c c\u00e2u \u0111\u1ec3 c\u00e2y ra th\u1eadt nhi\u1ec1u qu\u1ea3!"), U("Each right answer makes the tree grow." & vbCr & "Answer them all to make the tree full of fruit!"))), th
    vx = SW * 0.62: vy = SH * 0.15: vw = SW * 0.34: vh = SH * 0.7
    i = 0
    For Each r In rows
        i = i + 1
        q = CellAt(r, 0): a = CellAt(r, 1)
        If Len(a) = 0 Then a = TX(U("(Gi\u00e1o vi\u00ean nh\u1eadn x\u00e9t c\u00e2u tr\u1ea3 l\u1eddi)"), U("(Teacher checks the answer)"))
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("C\u00e2u "), U("Question ")) & i & "/" & n
        AddBox s, SW * 0.04, SH * 0.15, SW * 0.55, SH * 0.4, th.Card, q, FitFont(q, SW * 0.51, SH * 0.4, FS(32), 12), th.Text, th, True, -1, th.Primary
        Set ans = AddBox(s, SW * 0.04, SH * 0.58, SW * 0.55, SH * 0.18, th.Good, a, FitFont(a, SW * 0.51, SH * 0.18, FS(26), 10), th.OnPrimary, th)
        ans.Name = "CLG_Answer"
        Set gr = s.Shapes.AddShape(msoShapeOval, vx, vy + vh * 0.86, vw, vh * 0.12)
        gr.Fill.Solid: gr.Fill.ForeColor.RGB = RGB(139, 195, 74): gr.Line.Visible = msoFalse
        If mountain Then
            DrawMountain s, vx, vy, vw, vh
            ' Nguoi leo co hieu ung hien / an rieng nen ve thanh mot nhom
            gCharNoParts = True
            Set oldG = DrawClimber(s, vx, vy, vw, vh, i - 1, n, th.Accent)
            Set newG = DrawClimber(s, vx, vy, vw, vh, i, n, th.Accent)
            gCharNoParts = False
        Else
            If gCharOn Then DrawKid s, vx + vw * 0.08, vy + vh * 0.93, vh * 0.32, th.Accent, IIf(i = n, "CHEER", "WAVE"), i, 1
            Set oldG = DrawTree(s, vx, vy, vw, vh, i - 1, n)
            Set newG = DrawTree(s, vx, vy, vw, vh, i, n)
        End If
        oldG.Name = "CLG_Stage0": newG.Name = "CLG_Stage1"
        Set b = AddBox(s, SW * 0.04, SH * 0.86, SW * 0.24, SH * 0.1, th.Primary, TX(U("\u0110\u00daNG R\u1ed2I!"), U("CORRECT!")), FS(20), th.OnPrimary, th)
        b.Name = "CLG_ShowAnswer"
        Set seq = NewSeq(s)
        TrigClick seq, b, ans, False, msoAnimEffectZoom
        TrigWith seq, oldG, True
        TrigWith seq, newG, False, IIf(mountain, msoAnimEffectFade, msoAnimEffectGrowAndTurn)
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenTrongCay = ""
End Function

' ---------------------------------------------------------------------------
'  37. CO ON TAP
' ---------------------------------------------------------------------------
Public Function GenCoOnTap(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, teams As Long, total As Long, cols As Long, rws As Long, k As Long
    Dim ax As Single, ay As Single, aw As Single, ah As Single, cw As Single, ch As Single, row As Long, col As Long
    Dim x As Single, y As Single, sq As Shape, txt As String, tok As Shape, names As String, b As Shape, t As Long, pop As Shape

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenCoOnTap = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u h\u1ecfi."): Exit Function
    Next r
    teams = CLng(Val(CStr(opts(2))))
    If teams < 1 Or teams > 4 Then GenCoOnTap = U("T\u00f9y ch\u1ecdn S\u1ed1 \u0111\u1ed9i ph\u1ea3i t\u1eeb 1 \u0111\u1ebfn 4."): Exit Function
    n = rows.Count
    AddIntroSlide title, TX(U("C\u00e1c \u0111\u1ed9i l\u1ea7n l\u01b0\u1ee3t b\u1ea5m TUNG X\u00daC X\u1eaeC, qu\u00e2n c\u1edd t\u1ef1 \u0111i." & vbCr & "D\u1eebng \u1edf \u00f4 n\u00e0o th\u00ec tr\u1ea3 l\u1eddi c\u00e2u h\u1ecfi c\u1ee7a \u00f4 \u0111\u00f3." & vbCr & "\u0110\u1ed9i n\u00e0o v\u1ec1 \u0110\u00cdCH tr\u01b0\u1edbc s\u1ebd th\u1eafng!"), U("Teams take turns to click ROLL THE DICE; the piece moves by itself." & vbCr & "Answer the question on the square you land on." & vbCr & "The first team to reach FINISH wins!")), th
    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    total = n + 2
    cols = 8
    rws = (total + cols - 1) \ cols
    ax = SW * 0.03: ay = SH * 0.14: aw = SW * 0.7: ah = SH * 0.82
    cw = aw / cols: ch = ah / rws
    If ch > cw * 1.1 Then ch = cw * 1.1
    For k = 0 To total - 1
        row = k \ cols
        col = k Mod cols
        If row Mod 2 = 1 Then col = cols - 1 - col
        x = ax + col * cw: y = ay + row * ch
        If k = 0 Then
            txt = TX(U("XU\u1ea4T PH\u00c1T"), U("START"))
        ElseIf k = total - 1 Then
            txt = TX(U("\u0110\u00cdCH"), U("FINISH"))
        Else
            txt = CStr(k)
        End If
        Set sq = AddBox(s, x + cw * 0.05, y + ch * 0.05, cw * 0.9, ch * 0.9, IIf(k = 0 Or k = total - 1, th.Accent, Palette(k)), txt, IIf(k = 0 Or k = total - 1, FS(11), FS(20)), RGB(255, 255, 255), th)
        sq.Shadow.Visible = msoFalse
        sq.Name = "CLG_Sq" & k
        s.Tags.Add "CLG_SQX_" & k, CStr(x + cw / 2)
        s.Tags.Add "CLG_SQY_" & k, CStr(y + ch / 2)
    Next k
    s.Tags.Add "CLG_TOKOFF", CStr(cw * 0.2)
    For t = 1 To teams
        If t > 1 Then names = names & CellSep()
        names = names & TX(U("\u0110\u1ed9i "), U("Team ")) & t
        If gCharOn Then
            Set tok = DrawKid(s, 0, 0, IIf(ch < cw, ch, cw) * 0.6, TeamColor(t - 1), "STAND", t - 1, 1, "CLG_Tok" & t)
            KidPlace s, tok, ax + cw / 2 + cw * 0.2 * IIf((t - 1) Mod 2 = 0, -1, 1) - tok.Width / 2, ay + ch / 2 + cw * 0.2 * IIf(t <= 2, -1, 1) - tok.Height / 2
        Else
            Set tok = s.Shapes.AddShape(msoShapeOval, 0, 0, cw * 0.3, cw * 0.3)
            tok.Fill.Solid: tok.Fill.ForeColor.RGB = TeamColor(t - 1)
            tok.Line.ForeColor.RGB = RGB(255, 255, 255): tok.Line.Weight = 2.5
            tok.Name = "CLG_Tok" & t
            tok.Left = ax + cw / 2 + cw * 0.2 * IIf((t - 1) Mod 2 = 0, -1, 1) - tok.Width / 2
            tok.Top = ay + ch / 2 + cw * 0.2 * IIf(t <= 2, -1, 1) - tok.Height / 2
        End If
        s.Tags.Add "CLG_P_" & t, "0"
    Next t
    s.Tags.Add "CLG_N", CStr(n)
    s.Tags.Add "CLG_TEAMS", CStr(teams)
    s.Tags.Add "CLG_TURN", "1"
    s.Tags.Add "CLG_NAMES", names
    s.Tags.Add "CLG_QS", JoinCol(rows, 0)
    s.Tags.Add "CLG_AS", JoinCol(rows, 1)
    s.Tags.Add "CLG_TXT_WIN", TX(U(" v\u1ec1 \u0111\u00edch! Ch\u00fac m\u1eebng!"), U(" reached the finish! Congratulations!"))
    s.Tags.Add "CLG_TXT_SQ", TX(U("\u00d4"), U("Square"))
    s.Tags.Add "CLG_TXT_TURN", TX(U("L\u01b0\u1ee3t: "), U("Turn: "))

    ' Bang dieu khien ben phai
    Set b = AddBox(s, SW * 0.77, SH * 0.15, SW * 0.2, SH * 0.1, th.Card, TX(U("L\u01b0\u1ee3t: \u0110\u1ed9i 1"), U("Turn: Team 1")), FS(20), th.Text, th, True, -1, th.Primary)
    b.Name = "CLG_Turn"
    Set b = AddBox(s, SW * 0.82, SH * 0.29, SW * 0.1, SW * 0.1, RGB(255, 255, 255), "?", FS(44), th.Text, th, True, -1, th.Text)
    b.Name = "CLG_Dice"
    Set b = MacroBtn(s, SW * 0.77, SH * 0.5, SW * 0.2, SH * 0.14, th.Good, TX(U("TUNG X\u00daC X\u1eaeC"), U("ROLL THE DICE")), "CLG_CoTung", th)
    Set b = MacroBtn(s, SW * 0.77, SH * 0.86, SW * 0.2, SH * 0.09, RGB(120, 120, 120), TX(U("Ch\u01a1i l\u1ea1i"), U("Play again")), "CLG_CoLai", th)
    For t = 1 To teams
        Set b = AddLabel(s, SW * 0.77, SH * 0.66 + (t - 1) * SH * 0.045, SW * 0.2, SH * 0.045, TX(U("\u25cf  \u0110\u1ed9i "), U("\u25cf Team ")) & t, FS(14), TeamColor(t - 1), th, True, ppAlignLeft)
    Next t
    ' Hop cau hoi (an)
    Set pop = AddBox(s, SW * 0.08, SH * 0.2, SW * 0.6, SH * 0.6, th.Card, "", FS(12), th.Text, th, True, -1, th.Accent)
    pop.Name = "CLG_PopBox": pop.Tags.Add "CLG_GROUP", "POP"
    Set b = AddBox(s, SW * 0.1, SH * 0.23, SW * 0.56, SH * 0.3, th.Card, "", FS(26), th.Text, th, True)
    b.Line.Visible = msoFalse: b.Shadow.Visible = msoFalse
    b.Name = "CLG_PopQ": b.Tags.Add "CLG_GROUP", "POP"
    Set b = AddBox(s, SW * 0.1, SH * 0.55, SW * 0.56, SH * 0.12, th.Good, "", FS(22), th.OnPrimary, th)
    b.Name = "CLG_PopA": b.Tags.Add "CLG_GROUP", "POP"
    Set b = MacroBtn(s, SW * 0.12, SH * 0.69, SW * 0.2, SH * 0.08, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), "CLG_CoDapAn", th)
    b.Name = "CLG_PopBtnA": b.Tags.Add "CLG_GROUP", "POP"
    Set b = MacroBtn(s, SW * 0.44, SH * 0.69, SW * 0.2, SH * 0.08, th.Accent, TX(U("\u0110\u00f3ng"), U("Close")), "CLG_CoDong", th)
    b.Name = "CLG_PopClose": b.Tags.Add "CLG_GROUP", "POP"
    For Each b In s.Shapes
        If b.Tags("CLG_GROUP") = "POP" Then b.Visible = msoFalse
    Next b
    AddEndSlide title, th
    GenCoOnTap = ""
End Function

' ---------------------------------------------------------------------------
'  38. PHONG THOAT HIEM
' ---------------------------------------------------------------------------
Private Function DigitsOnly(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Not Mid$(s, i, 1) Like "#" Then Exit Function
    Next i
    DigitsOnly = True
End Function

Public Function GenThoatHiem(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, code As String, hint As String, k As Long, intro As Slide
    Dim b As Shape, door As Shape, kx As Single, ky As Single, kw As Single, kh As Single, key As String, shp As Shape

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenThoatHiem = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u \u0111\u1ed1."): Exit Function
        code = Replace(CellAt(r, 1), " ", "")
        If Not DigitsOnly(code) Or Len(code) > 6 Then GenThoatHiem = U("D\u00f2ng ") & i & U(": M\u00e3 m\u1edf c\u1eeda ph\u1ea3i l\u00e0 s\u1ed1, t\u1eeb 1 \u0111\u1ebfn 6 ch\u1eef s\u1ed1."): Exit Function
    Next r
    n = rows.Count
    AddIntroSlide title, TX(U("C\u1ea3 l\u1edbp b\u1ecb nh\u1ed1t trong "), U("The class is locked in ")) & n & TX(U(" c\u0103n ph\u00f2ng!" & vbCr & "M\u1ed7i ph\u00f2ng c\u00f3 m\u1ed9t c\u00e2u \u0111\u1ed1, l\u1eddi gi\u1ea3i l\u00e0 m\u00e3 s\u1ed1 m\u1edf c\u1eeda." & vbCr & "B\u1ea5m c\u00e1c ph\u00edm s\u1ed1 r\u1ed3i b\u1ea5m M\u1ede. \u0110\u00fang m\u00e3 th\u00ec c\u1eeda m\u1edf sang ph\u00f2ng ti\u1ebfp theo."), U(" rooms!" & vbCr & "Each room has a puzzle; the answer is the code to the door." & vbCr & "Type the numbers and click OPEN. The right code opens the door.")), th
    ' Nut BAT DAU: dat lai cac phong roi vao phong 1
    Set intro = ActivePresentation.Slides(gAt - 1)
    LinkStart intro, "CLG_ThoatHiemBatDau"
    i = 0
    For Each r In rows
        i = i + 1
        code = Replace(CellAt(r, 1), " ", "")
        hint = CellAt(r, 2)
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("Ph\u00f2ng "), U("Room ")) & i & "/" & n
        s.Tags.Add "CLG_CODE", code
        s.Tags.Add "CLG_TYPED", ""
        s.Tags.Add "CLG_TXT_OK", TX(U("C\u1eeda \u0111\u00e3 m\u1edf!"), U("Door open!"))
        s.Tags.Add "CLG_TXT_NO", TX(U("Sai m\u00e3, th\u1eed l\u1ea1i!"), U("Wrong code, try again!"))
        AddBox s, SW * 0.04, SH * 0.14, SW * 0.56, SH * 0.42, th.Card, CellAt(r, 0), FitFont(CellAt(r, 0), SW * 0.52, SH * 0.42, FS(30), 11), th.Text, th, True, -1, th.Primary
        ' Cua
        Set door = s.Shapes.AddShape(msoShapeRectangle, SW * 0.68, SH * 0.14, SW * 0.24, SH * 0.5)
        door.Fill.Solid: door.Fill.ForeColor.RGB = RGB(33, 33, 33): door.Line.ForeColor.RGB = RGB(93, 64, 55): door.Line.Weight = 8
        door.Name = "CLG_DoorFrame"
        Set door = AddBox(s, SW * 0.68, SH * 0.14, SW * 0.24, SH * 0.5, RGB(255, 236, 179), U("\u2600"), FS(60), RGB(255, 160, 0), th, True, msoShapeRectangle)
        door.Name = "CLG_DoorOpen"
        door.Visible = msoFalse
        Set door = AddBox(s, SW * 0.68, SH * 0.14, SW * 0.24, SH * 0.5, RGB(141, 85, 36), TX(U("KH\u00d3A"), U("LOCKED")), FS(40), RGB(255, 202, 40), th, True, msoShapeRectangle, RGB(93, 55, 22))
        door.Name = "CLG_DoorClosed"
        If gCharOn Then DrawExplorer s, SW * 0.64, SH * 0.64, SH * 0.24, "POINT", i, 1, "CLG_Kid"
        Set b = AddBox(s, SW * 0.66, SH * 0.67, SW * 0.28, SH * 0.1, RGB(38, 50, 56), String$(Len(code), "_"), FS(30), RGB(105, 240, 174), th, True, msoShapeRectangle)
        b.TextFrame.TextRange.Font.Name = "Consolas"
        b.Name = "CLG_CodeBox"
        Set b = AddLabel(s, SW * 0.62, SH * 0.78, SW * 0.36, SH * 0.06, "", FS(18), th.Bad, th, True, ppAlignCenter)
        b.Name = "CLG_Msg"
        ' Ban phim so
        kx = SW * 0.04: ky = SH * 0.6: kw = SW * 0.085: kh = SH * 0.115
        For k = 0 To 11
            Select Case k
                Case 0 To 8: key = CStr(k + 1)
                Case 9: key = "0"
                Case 10: key = TX(U("X\u00f3a"), U("Del"))
                Case 11: key = TX(U("M\u1ede"), U("OPEN"))
            End Select
            Set b = AddBox(s, kx + (k Mod 6) * (kw + SW * 0.008), ky + (k \ 6) * (kh + SH * 0.012), kw, kh, IIf(k = 11, th.Good, IIf(k = 10, th.Bad, th.Primary)), key, FS(IIf(k >= 10, 18, 28)), th.OnPrimary, th)
            b.Name = "CLG_Key" & k
            If k <= 9 Then
                b.Tags.Add "CLG_KEY", key
                LinkMacro b, "CLG_PhimSo"
            ElseIf k = 10 Then
                LinkMacro b, "CLG_PhimXoa"
            Else
                LinkMacro b, "CLG_PhimMo"
            End If
        Next k
        If Len(hint) > 0 Then
            Set b = MacroBtn(s, SW * 0.04, SH * 0.87, SW * 0.14, SH * 0.09, th.Accent, TX(U("G\u1ee3i \u00fd"), U("Hint")), "CLG_GoiY", th)
            Set b = AddBox(s, SW * 0.2, SH * 0.87, SW * 0.4, SH * 0.09, th.Card, hint, FitFont(hint, SW * 0.38, SH * 0.09, FS(16), 8), th.Text, th, False, -1, th.Accent)
            b.Name = "CLG_HintBox"
            b.Visible = msoFalse
        End If
        Set b = AddNextButton(s, th, IIf(i < n, TX(U("Ph\u00f2ng ti\u1ebfp  \u25ba"), U("Next room \u25ba")), TX(U("Tho\u00e1t ra  \u25ba"), U("Escape \u25ba"))))
        b.Name = "CLG_NextRoom"
        b.Visible = msoFalse
    Next r
    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    Set b = AddBox(s, SW * 0.15, SH * 0.3, SW * 0.7, SH * 0.25, th.Good, TX(U("THO\u00c1T HI\u1ec2M TH\u00c0NH C\u00d4NG!"), U("ESCAPED!")), FS(44), th.OnPrimary, th)
    b.Line.Visible = msoTrue: b.Line.ForeColor.RGB = RGB(255, 255, 255): b.Line.Weight = 6
    If gCharOn Then
        DrawExplorer s, SW * 0.38, SH * 0.94, SH * 0.32, "CHEER", 0, 1, "CLG_KidL"
        DrawExplorer s, SW * 0.52, SH * 0.94, SH * 0.32, "JUMP", 1, -1, "CLG_KidR"
    End If
    AddNextButton s, th
    AddEndSlide title, th
    GenThoatHiem = ""
End Function

' ---------------------------------------------------------------------------
'  39. TIM TU TRONG BANG CHU
' ---------------------------------------------------------------------------
Public Function GenTimTu(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, words() As String, shown() As String, g As Long, maxL As Long
    Dim grid() As String, ok As Boolean, tries As Long, k As Long, dr As Long, dc As Long, r0 As Long, c0 As Long, L As Long, j As Long
    Dim wp As String, cell As Shape, cs As Single, ax As Single, ay As Single, rr As Long, cc As Long, lbl As Shape, b As Shape
    Dim dirs As Variant, d As Long, ch As String, colN As Long

    n = rows.Count
    ReDim words(0 To n - 1): ReDim shown(0 To n - 1)
    i = 0
    For Each r In rows
        words(i) = Replace(Replace(UCase$(Plain(CellAt(r, 0))), " ", ""), "-", "")
        For j = 1 To Len(words(i))
            If Not Mid$(words(i), j, 1) Like "[A-Z]" Then GenTimTu = U("D\u00f2ng ") & (i + 1) & U(": t\u1eeb ch\u1ec9 \u0111\u01b0\u1ee3c c\u00f3 ch\u1eef c\u00e1i."): Exit Function
        Next j
        If Len(words(i)) < 2 Then GenTimTu = U("D\u00f2ng ") & (i + 1) & U(": t\u1eeb qu\u00e1 ng\u1eafn."): Exit Function
        If Len(words(i)) > maxL Then maxL = Len(words(i))
        shown(i) = CellAt(r, 1)
        If Len(shown(i)) = 0 Then shown(i) = CellAt(r, 0)
        i = i + 1
    Next r
    g = maxL + 2
    If g < 8 Then g = 8
    If maxL > 12 Then GenTimTu = U("T\u1eeb d\u00e0i nh\u1ea5t c\u00f3 ") & maxL & U(" ch\u1eef c\u00e1i, t\u1ed1i \u0111a l\u00e0 12."): Exit Function
    If g > 12 Then g = 12
    ReDim grid(0 To g - 1, 0 To g - 1)
    dirs = Array(0, 1, 1, 0, 1, 1, -1, 1)
    Randomize
    For k = 0 To n - 1
        L = Len(words(k))
        ok = False
        For tries = 1 To 400
            d = Int(Rnd() * 4)
            dr = dirs(d * 2): dc = dirs(d * 2 + 1)
            r0 = Int(Rnd() * g): c0 = Int(Rnd() * g)
            If r0 + dr * (L - 1) >= 0 And r0 + dr * (L - 1) < g And c0 + dc * (L - 1) < g Then
                ok = True
                For j = 0 To L - 1
                    ch = grid(r0 + dr * j, c0 + dc * j)
                    If Len(ch) > 0 And ch <> Mid$(words(k), j + 1, 1) Then ok = False: Exit For
                Next j
                If ok Then
                    For j = 0 To L - 1
                        grid(r0 + dr * j, c0 + dc * j) = Mid$(words(k), j + 1, 1)
                    Next j
                    If k > 0 Then wp = wp & CellSep()
                    wp = wp & r0 & "," & c0 & "," & dr & "," & dc & "," & L
                    Exit For
                End If
            End If
        Next tries
        If Not ok Then GenTimTu = U("Kh\u00f4ng x\u1ebfp \u0111\u01b0\u1ee3c t\u1eeb """) & words(k) & U(""" v\u00e0o b\u1ea3ng. H\u00e3y b\u1edbt s\u1ed1 t\u1eeb ho\u1eb7c d\u00f9ng t\u1eeb ng\u1eafn h\u01a1n."): Exit Function
    Next k
    For rr = 0 To g - 1
        For cc = 0 To g - 1
            If Len(grid(rr, cc)) = 0 Then grid(rr, cc) = Chr$(65 + Int(Rnd() * 26))
        Next cc
    Next rr

    AddIntroSlide title, TX(U("C\u00e1c t\u1eeb \u0111\u01b0\u1ee3c gi\u1ea5u trong b\u1ea3ng ch\u1eef: theo h\u00e0ng ngang, c\u1ed9t d\u1ecdc ho\u1eb7c \u0111\u01b0\u1eddng ch\u00e9o." & vbCr & "B\u1ea5m ch\u1eef c\u00e1i \u0110\u1ea6U r\u1ed3i ch\u1eef c\u00e1i CU\u1ed0I c\u1ee7a t\u1eeb t\u00ecm \u0111\u01b0\u1ee3c." & vbCr & "\u0110\u00fang th\u00ec t\u1eeb \u0111\u01b0\u1ee3c t\u00f4 m\u00e0u v\u00e0 g\u1ea1ch trong danh s\u00e1ch."), U("Words are hidden across, down or diagonally." & vbCr & "Click the FIRST letter and then the LAST letter of a word." & vbCr & "A found word is coloured and crossed off the list.")), th
    Set s = NewGameSlide(th)
    AddTitleBar s, title, th, TX(U("T\u00ecm "), U("Find ")) & n & TX(U(" t\u1eeb"), U(" words"))
    colN = Mix(th.Card, RGB(255, 255, 255), 0.5)
    s.Tags.Add "CLG_N", CStr(n)
    s.Tags.Add "CLG_WP", wp
    s.Tags.Add "CLG_START", ""
    s.Tags.Add "CLG_COL_N", CStr(colN)
    s.Tags.Add "CLG_COL_SEL", CStr(RGB(255, 241, 118))
    s.Tags.Add "CLG_COL_BAD", CStr(RGB(239, 154, 154))
    cs = SH * 0.78 / g
    If cs > SW * 0.62 / g Then cs = SW * 0.62 / g
    ax = SW * 0.03: ay = SH * 0.135
    For rr = 0 To g - 1
        For cc = 0 To g - 1
            Set cell = s.Shapes.AddShape(msoShapeRectangle, ax + cc * cs, ay + rr * cs, cs, cs)
            cell.Fill.Solid: cell.Fill.ForeColor.RGB = colN
            cell.Line.ForeColor.RGB = Mix(th.Text, colN, 0.75): cell.Line.Weight = 0.75
            With cell.TextFrame
                .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
                .WordWrap = msoFalse
                .TextRange.Text = grid(rr, cc)
                .TextRange.Font.Size = cs * 0.55
                .TextRange.Font.Bold = msoTrue
                .TextRange.Font.Name = th.FontName
                .TextRange.Font.Color.RGB = th.Text
                .TextRange.ParagraphFormat.Alignment = ppAlignCenter
                .VerticalAnchor = msoAnchorMiddle
            End With
            cell.Name = "CLG_C_" & rr & "_" & cc
            LinkMacro cell, "CLG_TimTuChon"
        Next cc
    Next rr
    ax = ax + g * cs + SW * 0.03
    AddLabel s, ax, SH * 0.135, SW - ax - SW * 0.02, SH * 0.06, TX(U("Danh s\u00e1ch t\u1eeb"), U("Word list")), FS(18), th.Text, th, True, ppAlignLeft
    For k = 0 To n - 1
        Set lbl = AddLabel(s, ax, SH * 0.2 + k * SH * 0.052, SW - ax - SW * 0.02, SH * 0.05, (k + 1) & ". " & shown(k), FitFont(shown(k), SW - ax - SW * 0.04, SH * 0.05, FS(16), 8), th.Text, th, False, ppAlignLeft)
        lbl.Name = "CLG_W_" & k
    Next k
    Set b = MacroBtn(s, ax, SH * 0.88, SW * 0.12, SH * 0.08, th.Good, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), "CLG_TimTuDapAn", th)
    Set b = MacroBtn(s, ax + SW * 0.13, SH * 0.88, SW * 0.11, SH * 0.08, RGB(120, 120, 120), TX(U("L\u00e0m l\u1ea1i"), U("Reset")), "CLG_TimTuLai", th)
    Set b = AddBox(s, SW * 0.15, SH * 0.35, SW * 0.5, SH * 0.2, th.Good, TX(U("T\u00ecm \u0111\u1ee7 r\u1ed3i! Gi\u1ecfi qu\u00e1!"), U("All found! Great job!")), FS(36), th.OnPrimary, th)
    b.Name = "CLG_WIN"
    b.Visible = msoFalse
    AddNextButton s, th
    AddEndSlide title, th
    GenTimTu = ""
End Function

' ---------------------------------------------------------------------------
'  40. CONG CU LOP HOC: dong ho dem nguoc, chia nhom ngau nhien, tin hieu yen lang
' ---------------------------------------------------------------------------
Public Function GenCongCu(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, groups As Long, mins As Long, menu As Slide, sClock As Slide, sGroup As Slide, sQuiet As Slide
    Dim b As Shape, k As Long, presets As Variant, cols As Long, gw As Single, gh As Single, names As String, n As Long, seq As Effect

    groups = CLng(Val(CStr(opts(2))))
    If groups < 2 Or groups > 8 Then GenCongCu = U("T\u00f9y ch\u1ecdn S\u1ed1 nh\u00f3m ph\u1ea3i t\u1eeb 2 \u0111\u1ebfn 8."): Exit Function
    mins = CLng(Val(CStr(opts(3))))
    If mins < 1 Or mins > 60 Then GenCongCu = U("T\u00f9y ch\u1ecdn Th\u1eddi gian m\u1eb7c \u0111\u1ecbnh ph\u1ea3i t\u1eeb 1 \u0111\u1ebfn 60 ph\u00fat."): Exit Function
    For Each r In rows
        If Len(CellAt(r, 0)) > 0 Then
            If n > 0 Then names = names & CellSep()
            names = names & Replace(CellAt(r, 0), CellSep(), " ")
            n = n + 1
        End If
    Next r

    Set menu = NewGameSlide(th)
    Set sClock = NewGameSlide(th)
    Set sGroup = NewGameSlide(th)
    Set sQuiet = NewGameSlide(th)

    ' Menu
    AddTitleBar menu, title, th, TX(U("Ch\u1ecdn c\u00f4ng c\u1ee5"), U("Choose a tool"))
    Set b = AddBox(menu, SW * 0.05, SH * 0.25, SW * 0.28, SH * 0.45, th.Primary, U("\u23f1" & vbCr & "\u0110\u1ed3ng h\u1ed3 \u0111\u1ebfm ng\u01b0\u1ee3c"), FS(30), th.OnPrimary, th)
    LinkToSlide b, sClock
    Set b = AddBox(menu, SW * 0.36, SH * 0.25, SW * 0.28, SH * 0.45, th.Accent, U("\u263a \u263a" & vbCr & "Chia nh\u00f3m ng\u1eabu nhi\u00ean"), FS(30), th.OnPrimary, th)
    LinkToSlide b, sGroup
    Set b = AddBox(menu, SW * 0.67, SH * 0.25, SW * 0.28, SH * 0.45, th.Good, U("\u270b" & vbCr & "T\u00edn hi\u1ec7u y\u00ean l\u1eb7ng"), FS(30), th.OnPrimary, th)
    LinkToSlide b, sQuiet

    ' Dong ho
    AddTitleBar sClock, title, th, TX(U("\u0110\u1ed3ng h\u1ed3 \u0111\u1ebfm ng\u01b0\u1ee3c"), U("Countdown timer"))
    sClock.Tags.Add "CLG_LEFT", CStr(mins * 60)
    sClock.Tags.Add "CLG_TOTAL", CStr(mins * 60)
    Set b = AddBox(sClock, SW * 0.2, SH * 0.15, SW * 0.6, SH * 0.36, RGB(38, 50, 56), Format$(mins, "00") & ":00", FS(110), RGB(105, 240, 174), th, True)
    b.TextFrame.TextRange.Font.Name = "Consolas"
    b.Name = "CLG_Time"
    presets = Array(1, 2, 3, 5, 10, 15)
    For k = 0 To 5
        Set b = MacroBtn(sClock, SW * 0.08 + k * SW * 0.145, SH * 0.55, SW * 0.13, SH * 0.1, th.Card, presets(k) & TX(U(" ph\u00fat"), U(" min")), "CLG_DongHoDat", th, FS(18))
        b.TextFrame.TextRange.Font.Color.RGB = th.Text
        b.Tags.Add "CLG_SEC", CStr(presets(k) * 60)
    Next k
    Set b = MacroBtn(sClock, SW * 0.14, SH * 0.7, SW * 0.22, SH * 0.12, th.Good, TX(U("\u25b6  B\u1eaeT \u0110\u1ea6U"), U("\u25b6 START")), "CLG_DongHoChay", th)
    Set b = MacroBtn(sClock, SW * 0.39, SH * 0.7, SW * 0.22, SH * 0.12, th.Accent, TX(U("\u275a\u275a  T\u1ea0M D\u1eeaNG"), U("\u275a\u275a PAUSE")), "CLG_DongHoDung", th)
    Set b = MacroBtn(sClock, SW * 0.64, SH * 0.7, SW * 0.22, SH * 0.12, RGB(120, 120, 120), TX(U("\u21ba  \u0110\u1eb6T L\u1ea0I"), U("\u21ba RESET")), "CLG_DongHoLai", th)
    Set b = AddBox(sClock, SW * 0.25, SH * 0.22, SW * 0.5, SH * 0.22, th.Bad, TX(U("H\u1ebeT GI\u1edc!"), U("TIME'S UP!")), FS(60), th.OnPrimary, th)
    b.Name = "CLG_TimeUp"
    b.Visible = msoFalse
    Set b = AddBox(sClock, SW * 0.02, SH * 0.88, SW * 0.2, SH * 0.09, th.Primary, TX(U("\u25c4  Menu"), U("\u25c4 Menu")), FS(18), th.OnPrimary, th)
    LinkToSlide b, menu

    ' Chia nhom
    AddTitleBar sGroup, title, th, TX(U("Chia nh\u00f3m ng\u1eabu nhi\u00ean \u00b7 "), U("Random groups \u00b7 ")) & n & TX(U(" h\u1ecdc sinh"), U(" students"))
    sGroup.Tags.Add "CLG_NAMES", names
    sGroup.Tags.Add "CLG_GROUPS", CStr(groups)
    cols = IIf(groups <= 4, groups, (groups + 1) \ 2)
    gw = (SW * 0.94 - (cols - 1) * SW * 0.015) / cols
    gh = IIf(groups <= 4, SH * 0.6, SH * 0.3)
    For k = 1 To groups
        Set b = AddBox(sGroup, SW * 0.03 + ((k - 1) Mod cols) * (gw + SW * 0.015), SH * 0.14, gw, SH * 0.06, Palette(k - 1), TX(U("Nh\u00f3m "), U("Group ")) & k, FS(18), RGB(255, 255, 255), th)
        b.Top = SH * 0.14 + ((k - 1) \ cols) * (gh + SH * 0.08)
        Set b = AddBox(sGroup, b.Left, b.Top + SH * 0.065, gw, gh, th.Card, "", FitFont("Nguyen Van An", gw, gh / 6, FS(16), 8), th.Text, th, False, -1, Palette(k - 1))
        b.TextFrame.VerticalAnchor = msoAnchorTop
        b.Name = "CLG_Grp" & k
    Next k
    Set b = MacroBtn(sGroup, SW * 0.38, SH * 0.88, SW * 0.24, SH * 0.09, th.Good, TX(U("CHIA NH\u00d3M"), U("MAKE GROUPS")), "CLG_ChiaNhom", th)
    Set b = AddBox(sGroup, SW * 0.02, SH * 0.88, SW * 0.2, SH * 0.09, th.Primary, TX(U("\u25c4  Menu"), U("\u25c4 Menu")), FS(18), th.OnPrimary, th)
    LinkToSlide b, menu

    ' Yen lang (khong macro: nhap nhay lap lai)
    AddTitleBar sQuiet, title, th
    Set b = AddBox(sQuiet, SW * 0.25, SH * 0.2, SW * 0.5, SH * 0.45, th.Primary, TX(U("SU\u1ef4T!" & vbCr & "C\u1ea3 l\u1edbp y\u00ean l\u1eb7ng nh\u00e9"), U("SHHH!" & vbCr & "Quiet please")), FS(54), th.OnPrimary, th, True, msoShapeOval)
    b.Name = "CLG_Quiet"
    Set seq = sQuiet.TimeLine.MainSequence.AddEffect(b, msoAnimEffectFlashBulb, , msoAnimTriggerWithPrevious)
    seq.Timing.RepeatCount = 9999
    seq.Timing.Duration = 1
    Set b = AddBox(sQuiet, SW * 0.02, SH * 0.88, SW * 0.2, SH * 0.09, th.Primary, TX(U("\u25c4  Menu"), U("\u25c4 Menu")), FS(18), th.OnPrimary, th)
    LinkToSlide b, menu
    GenCongCu = ""
End Function
