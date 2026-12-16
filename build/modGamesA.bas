Attribute VB_Name = "modGamesA"
' ===========================================================================
'  Tro choi lop hoc - Cac tro KHONG can macro (chi dung trigger, hyperlink)
'  Dung hay sai, Trac nghiem loai tru, Hop qua bi mat, O chu,
'  Manh ghep bi an, Lat the tri nho
'  Moi ham Gen* tra ve "" neu thanh cong, nguoc lai tra ve thong bao loi.
'  Kiem tra du lieu TRUOC khi tao slide.
' ===========================================================================
Option Explicit

Public Function Palette(ByVal i As Long) As Long
    Select Case i Mod 6
        Case 0: Palette = RGB(198, 40, 40)
        Case 1: Palette = RGB(191, 54, 12)
        Case 2: Palette = RGB(30, 110, 36)
        Case 3: Palette = RGB(21, 101, 192)
        Case 4: Palette = RGB(123, 31, 162)
        Case Else: Palette = RGB(0, 105, 92)
    End Select
End Function

' Slide gioi thieu luat choi (ban 1.6, dot C): ten tro co lon ben trai, cac buoc
' choi danh so, nut BAT DAU; ben phai la nhan vat (Cu Meo cho mam non)
Public Sub AddIntroSlide(ByVal title As String, ByVal rules As String, ByRef th As ThemeT)
    Dim s As Slide, b As Shape, steps As Variant, k As Long, n As Long, y As Single, d As Single, txt As String
    Dim stepH As Single, textW As Single
    Set s = NewGameSlide(th)
    s.Tags.Add "CLG_PART", "INTRO"
    textW = IIf(gCharOn, SW * 0.6, SW * 0.86)
    Set b = AddLabel(s, SW * 0.06, SH * 0.07, textW, SH * 0.2, title, FitFont(title, textW, SH * 0.2, FS(50), 22), th.Primary, th, True, ppAlignLeft)
    b.TextFrame.VerticalAnchor = msoAnchorBottom
    b.Name = "CLG_IntroTitle"
    Set b = s.Shapes.AddShape(msoShapeRoundedRectangle, SW * 0.06, SH * 0.29, SW * 0.14, SH * 0.014)
    b.Fill.Solid: b.Fill.ForeColor.RGB = th.Accent: b.Line.Visible = msoFalse
    b.Adjustments(1) = 0.5
    b.Name = "CLG_IntroBar"
    ' Cac buoc choi: moi dong mot buoc, toi da 4
    steps = Split(Replace(rules, vbLf, vbCr), vbCr)
    n = 0
    For k = 0 To UBound(steps)
        If Len(Trim$(CStr(steps(k)))) > 0 Then n = n + 1
    Next k
    If n > 4 Then n = 4
    If n = 0 Then n = 1
    stepH = SH * 0.42 / n
    If stepH > SH * 0.13 Then stepH = SH * 0.13
    d = stepH * 0.62
    If d > SH * 0.075 Then d = SH * 0.075
    y = SH * 0.34
    n = 0
    For k = 0 To UBound(steps)
        txt = Trim$(CStr(steps(k)))
        If Len(txt) > 0 And n < 4 Then
            n = n + 1
            Set b = AddBox(s, SW * 0.06, y + (stepH - d) / 2, d, d, th.Primary, CStr(n), d * 0.5, th.OnPrimary, th, True, msoShapeOval)
            b.TextFrame.MarginLeft = 0: b.TextFrame.MarginRight = 0
            b.Shadow.Visible = msoFalse
            b.Name = "CLG_StepNum" & n
            Set b = AddLabel(s, SW * 0.06 + d + SW * 0.02, y, textW - d - SW * 0.02, stepH, txt, FitFont(txt, textW - d - SW * 0.03, stepH, FS(22), 12), th.Text, th, False, ppAlignLeft)
            b.Name = "CLG_StepText" & n
            y = y + stepH
        End If
    Next k
    Set b = AddBox(s, SW * 0.06, SH * 0.84, SW * 0.26, SH * 0.11, th.Primary, TX(U("B\u1eaeT \u0110\u1ea6U  \u25ba"), U("START \u25ba")), FS(24), th.OnPrimary, th)
    b.Name = "CLG_Start"
    LinkNext b
    ' Nhan vat chao
    If gCharOn Then
        If GameLevel(gGame) = "MN" Then
            DrawOwl s, SW * 0.82, SH * 0.86, SH * 0.5, "CLG_IntroOwl"
            AddBubble s, SW * 0.68, SH * 0.12, SW * 0.28, SH * 0.18, TX(U("Ch\u00e0o c\u00e1c b\u00e9!" & vbCr & "M\u00ecnh c\u00f9ng ch\u01a1i nh\u00e9!"), U("Hello kids!" & vbCr & "Let's play!")), th, "CLG_IntroBubble", 0.5
        Else
            If ExplorerGame(gGame) Then
                DrawExplorer s, SW * 0.8, SH * 0.92, SH * 0.62, "WAVE", 1, -1, "CLG_IntroKid"
            Else
                DrawKid s, SW * 0.8, SH * 0.92, SH * 0.62, TeamColor(1), "WAVE", 1, -1, "CLG_IntroKid"
            End If
        End If
    Else
        AddStar s, SW * 0.74, SH * 0.3, SH * 0.3, RGB(255, 202, 40), -10
    End If
    If gSoundOn Then
        On Error Resume Next
        s.SlideShowTransition.SoundEffect.Name = "Chime"
        On Error GoTo 0
    End If
End Sub

' Tro kham pha dung nha tham hiem thay cho hoc sinh thuong (ban 1.9)
Public Function ExplorerGame(ByVal g As String) As Boolean
    ExplorerGame = (g = "THOATHIEM" Or g = "KHOBAU" Or g = "MECUNG")
End Function

' Bong bong loi thoai cua nhan vat (duoi nhon chi xuong goc duoi, tailX: 0..1 theo chieu ngang)
Public Function AddBubble(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                          ByVal text As String, ByRef th As ThemeT, Optional ByVal nm As String = "", Optional ByVal tailX As Single = 0.7) As Shape
    Dim b As Shape
    Set b = s.Shapes.AddShape(msoShapeRoundedRectangularCallout, x, y, w, h)
    b.Fill.Solid: b.Fill.ForeColor.RGB = RGB(255, 255, 255)
    b.Line.Visible = msoTrue: b.Line.ForeColor.RGB = th.Primary: b.Line.Weight = 2.5
    On Error Resume Next
    b.Adjustments(1) = tailX - 0.5
    b.Adjustments(2) = 0.85
    On Error GoTo 0
    StyleText b, text, FitFont(text, w * 0.9, h * 0.85, FS(24), 12), th.Text, th, True, ppAlignCenter
    If Len(nm) > 0 Then b.Name = nm
    Set AddBubble = b
End Function

Public Sub AddStar(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal size As Single, ByVal color As Long, Optional ByVal rot As Single = 0)
    Dim st As Shape
    Set st = s.Shapes.AddShape(msoShape5pointStar, x, y, size, size)
    Paint st, color
    st.Line.Visible = msoFalse
    st.Rotation = rot
    SoftShadow st
End Sub

' Slide ket thuc (ban 1.6, dot C): loi khen, cup o giua, hai ban nhay mung;
' phao giay chi roi o dai tren cung, khong de len chu
Public Sub AddEndSlide(ByVal title As String, ByRef th As ThemeT)
    Dim s As Slide, b As Shape, i As Long, txt As String
    Set s = NewGameSlide(th)
    s.Tags.Add "CLG_PART", "END"
    s.SlideShowTransition.AdvanceOnClick = msoTrue
    Randomize 7
    For i = 1 To 28
        Set b = s.Shapes.AddShape(IIf(i Mod 3 = 0, msoShapeOval, msoShapeRectangle), SW * (0.02 + 0.96 * Rnd()), SH * (0.015 + 0.1 * Rnd()), SH * 0.016, SH * 0.032)
        b.Fill.Solid: b.Fill.ForeColor.RGB = TeamColor(i): b.Line.Visible = msoFalse
        b.Rotation = Int(Rnd() * 180)
        b.Name = "CLG_Confetti" & i
    Next i
    Randomize
    txt = TX(U("HO\u00c0N TH\u00c0NH!"), U("COMPLETE!"))
    Set b = AddLabel(s, SW * 0.1, SH * 0.15, SW * 0.8, SH * 0.17, txt, FS(54), th.Good, th, True, ppAlignCenter)
    b.Name = "CLG_EndTitle"
    txt = TX(U("C\u1ea3m \u01a1n c\u00e1c em \u0111\u00e3 tham gia tr\u00f2 "), U("Thank you for playing ")) & title
    Set b = AddLabel(s, SW * 0.1, SH * 0.32, SW * 0.8, SH * 0.09, txt, FitFont(txt, SW * 0.8, SH * 0.09, FS(24), 12), th.Text, th, False, ppAlignCenter)
    b.Name = "CLG_EndThanks"
    If gCharOn Then
        DrawCup s, SW * 0.5, SH * 0.86, SH * 0.36, "CLG_EndCup"
        If GameLevel(gGame) = "MN" Then
            DrawOwl s, SW * 0.24, SH * 0.88, SH * 0.36, "CLG_EndOwl"
            AddBubble s, SW * 0.29, SH * 0.43, SW * 0.17, SH * 0.1, TX(U("C\u00e1c b\u00e9 gi\u1ecfi qu\u00e1!"), U("Well done, kids!")), th, "CLG_EndBubble", 0.1
        Else
            DrawKid s, SW * 0.24, SH * 0.92, SH * 0.44, TeamColor(0), "CHEER", 0, 1, "CLG_EndKidL"
        End If
        If GameLevel(gGame) = "MN" Then
            DrawAnimal s, Int(Rnd() * 4), SW * 0.7, SH * 0.9, SH * 0.26, "CLG_EndPet1"
            DrawAnimal s, 4 + Int(Rnd() * 4), SW * 0.84, SH * 0.9, SH * 0.26, "CLG_EndPet2"
        ElseIf ExplorerGame(gGame) Then
            DrawExplorer s, SW * 0.76, SH * 0.92, SH * 0.44, "JUMP", 3, -1, "CLG_EndKidR"
        Else
            DrawKid s, SW * 0.76, SH * 0.92, SH * 0.44, TeamColor(2), "JUMP", 3, -1, "CLG_EndKidR"
        End If
    Else
        AddStar s, SW * 0.36, SH * 0.56, SH * 0.14, RGB(255, 202, 40), -10
        AddStar s, SW * 0.5 - SH * 0.09, SH * 0.52, SH * 0.18, RGB(255, 193, 7), 0
        AddStar s, SW * 0.64 - SH * 0.14, SH * 0.56, SH * 0.14, RGB(255, 202, 40), 10
    End If
    If gSoundOn Then
        On Error Resume Next
        s.SlideShowTransition.SoundEffect.Name = "Applause"
        On Error GoTo 0
    End If
    AddNextButton s, th
End Sub

' 1 = Dung, 0 = Sai, -1 = khong hop le
Private Function ParseTF(ByVal s As String) As Long
    s = Norm(s)
    If s = Norm(U("\u0111\u00fang")) Or s = Norm(U("\u0111")) Or s = "dung" Or s = "d" Or s = "true" Or s = "t" Or s = "x" Or s = "1" Then
        ParseTF = 1
    ElseIf s = "sai" Or s = "s" Or s = "false" Or s = "f" Or s = "0" Then
        ParseTF = 0
    Else
        ParseTF = -1
    End If
End Function

' ---------------------------------------------------------------------------
'  1. DUNG HAY SAI
' ---------------------------------------------------------------------------
Public Function GenDungSai(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, ans As Long, expl As String, stmt As String
    Dim s As Slide, card As Shape, bT As Shape, bF As Shape, fbOk As Shape, fbNo As Shape, seq As Sequence

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenDungSai = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 nh\u1eadn \u0111\u1ecbnh."): Exit Function
        If ParseTF(CellAt(r, 1)) < 0 Then GenDungSai = U("D\u00f2ng ") & i & U(": c\u1ed9t \u0110\u00e1p \u00e1n ph\u1ea3i l\u00e0 \u0110\u00fang ho\u1eb7c Sai."): Exit Function
    Next r

    n = rows.Count
    AddIntroSlide title, TX(U("\u0110\u1ecdc k\u1ef9 t\u1eebng nh\u1eadn \u0111\u1ecbnh." & vbCr & "Nh\u1eadn \u0111\u1ecbnh \u0111\u00fang: ch\u1ecdn \u0110\u00daNG. Nh\u1eadn \u0111\u1ecbnh sai: ch\u1ecdn SAI."), U("Read each statement carefully." & vbCr & "If it is true, choose TRUE. If it is false, choose FALSE.")), th
    i = 0
    For Each r In rows
        i = i + 1
        stmt = CellAt(r, 0)
        ans = ParseTF(CellAt(r, 1))
        expl = CellAt(r, 2)
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("C\u00e2u "), U("Question ")) & i & "/" & n
        Set card = AddBox(s, SW * 0.08, SH * 0.17, SW * 0.84, SH * 0.36, th.Card, stmt, FitFont(stmt, SW * 0.8, SH * 0.36, FS(36), 14), th.Text, th, True, -1, th.Primary)
        Set bT = AddBox(s, SW * 0.16, SH * 0.57, SW * 0.3, SH * 0.15, th.Good, TX(U("\u0110\u00daNG"), U("TRUE")), FS(34), th.OnPrimary, th)
        Set bF = AddBox(s, SW * 0.54, SH * 0.57, SW * 0.3, SH * 0.15, th.Bad, TX("SAI", "FALSE"), FS(34), th.OnPrimary, th)
        bT.Name = "CLG_True": bF.Name = "CLG_False"

        Dim okText As String
        okText = PraiseText(TX(U("Ch\u00ednh x\u00e1c!"), U("Correct!"))) & " "
        If Len(expl) > 0 Then okText = okText & expl
        Set fbOk = AddBox(s, SW * 0.12, SH * 0.75, SW * 0.66, SH * 0.12, th.Good, okText, FitFont(okText, SW * 0.62, SH * 0.12, FS(22), 11), th.OnPrimary, th)
        Set fbNo = AddBox(s, SW * 0.12, SH * 0.75, SW * 0.66, SH * 0.12, th.Bad, EncText(TX(U("Ch\u01b0a \u0111\u00fang, th\u1eed l\u1ea1i nh\u00e9!"), U("Not quite, try again!"))), FS(22), th.OnPrimary, th)
        fbOk.Name = "CLG_FeedbackOk": fbNo.Name = "CLG_FeedbackNo"

        ' Nut ung voi dap an dung -> hien "Chinh xac"; nut con lai -> "Chua dung" roi tu tat
        Set seq = NewSeq(s)
        If ans = 1 Then
            TrigClick seq, bT, fbOk, False, msoAnimEffectZoom
        Else
            TrigClick seq, bT, fbNo
            TrigAfter seq, fbNo, 1.2, True
        End If
        Set seq = NewSeq(s)
        If ans = 0 Then
            TrigClick seq, bF, fbOk, False, msoAnimEffectZoom
        Else
            TrigClick seq, bF, fbNo
            TrigAfter seq, fbNo, 1.2, True
        End If
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenDungSai = ""
End Function

' ---------------------------------------------------------------------------
'  2. TRAC NGHIEM LOAI TRU
' ---------------------------------------------------------------------------
Public Function GenLoaiTru(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, k As Long, cnt As Long, ansIdx As Long, letter As String
    Dim s As Slide, q As Shape, opt As Shape, ov As Shape, okOv As Shape, btn As Shape, seq As Sequence
    Dim x As Single, y As Single, ow As Single, oh As Single, txt As String

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenLoaiTru = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u h\u1ecfi."): Exit Function
        cnt = 0
        For k = 1 To 4
            If Len(CellAt(r, k)) > 0 Then cnt = cnt + 1
        Next k
        If cnt < 2 Then GenLoaiTru = U("D\u00f2ng ") & i & U(": c\u1ea7n \u00edt nh\u1ea5t 2 l\u1ef1a ch\u1ecdn."): Exit Function
        letter = UCase$(Left$(CellAt(r, 5), 1))
        ansIdx = InStr("ABCD", letter)
        If ansIdx = 0 Or Len(letter) = 0 Then GenLoaiTru = U("D\u00f2ng ") & i & U(": \u0110\u00e1p \u00e1n \u0111\u00fang ph\u1ea3i l\u00e0 A, B, C ho\u1eb7c D."): Exit Function
        If Len(CellAt(r, ansIdx)) = 0 Then GenLoaiTru = U("D\u00f2ng ") & i & U(": \u00f4 l\u1ef1a ch\u1ecdn ") & letter & U(" \u0111ang tr\u1ed1ng."): Exit Function
    Next r

    n = rows.Count
    AddIntroSlide title, TX(U("C\u1ea3 l\u1edbp c\u00f9ng tham gia, m\u1ed7i em m\u1ed9t b\u1ea3ng con." & vbCr & "\u0110\u1ecdc c\u00e2u h\u1ecfi, ghi \u0111\u00e1p \u00e1n A, B, C ho\u1eb7c D r\u1ed3i gi\u01a1 b\u1ea3ng." & vbCr & "Ai sai th\u00ec ng\u1ed3i xu\u1ed1ng. B\u1ea1n tr\u1ee5 l\u1ea1i cu\u1ed1i c\u00f9ng l\u00e0 ng\u01b0\u1eddi chi\u1ebfn th\u1eafng!"), U("The whole class plays, each student with a mini whiteboard." & vbCr & "Read the question, write A, B, C or D and hold up your board." & vbCr & "Wrong answers sit down. The last one standing wins!")), th
    ow = SW * 0.42: oh = SH * 0.15
    i = 0
    For Each r In rows
        i = i + 1
        ansIdx = InStr("ABCD", UCase$(Left$(CellAt(r, 5), 1)))
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("C\u00e2u "), U("Question ")) & i & "/" & n
        txt = CellAt(r, 0)
        Set q = AddBox(s, SW * 0.06, SH * 0.15, SW * 0.88, SH * 0.3, th.Card, txt, FitFont(txt, SW * 0.84, SH * 0.3, FS(34), 14), th.Text, th, True, -1, th.Primary)
        Set okOv = Nothing
        For k = 1 To 4
            If Len(CellAt(r, k)) > 0 Then
                x = SW * IIf((k - 1) Mod 2 = 0, 0.06, 0.52)
                y = SH * IIf(k <= 2, 0.49, 0.67)
                txt = Mid$("ABCD", k, 1) & ". " & CellAt(r, k)
                Set opt = AddBox(s, x, y, ow, oh, th.Card, txt, FitFont(txt, ow * 0.95, oh, FS(26), 11), th.Text, th, True, -1, Palette(k - 1))
                opt.Name = "CLG_Opt" & k
                If k = ansIdx Then
                    Set ov = AddBox(s, x, y, ow, oh, th.Good, txt, opt.TextFrame.TextRange.Font.Size, th.OnPrimary, th)
                    Set okOv = ov
                Else
                    Set ov = AddBox(s, x, y, ow, oh, RGB(158, 158, 158), txt, opt.TextFrame.TextRange.Font.Size, RGB(255, 255, 255), th)
                    ov.TextFrame2.TextRange.Font.Strike = msoSingleStrike
                End If
                ov.Name = "CLG_Result" & k
                Set seq = NewSeq(s)
                TrigClick seq, opt, ov
            End If
        Next k
        Set btn = AddBox(s, SW * 0.06, SH * 0.86, SW * 0.22, SH * 0.1, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
        btn.Name = "CLG_ShowAnswer"
        Set seq = NewSeq(s)
        TrigClick seq, btn, okOv, False, msoAnimEffectZoom
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenLoaiTru = ""
End Function

' Hop qua: than hop, nap, ruy bang, no, so thu tu -> gop thanh mot nhom de bam
Private Function AddGift(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, ByVal color As Long, ByVal num As Long, ByRef th As ThemeT) As Shape
    Dim body As Shape, lid As Shape, rib As Shape, bowL As Shape, bowR As Shape, knot As Shape, badge As Shape
    Dim gold As Long, p As String
    gold = RGB(255, 202, 40)
    p = "CLG_G" & num & "_"
    Set body = s.Shapes.AddShape(msoShapeRectangle, x + w * 0.06, y + h * 0.36, w * 0.88, h * 0.64)
    Paint body, color: body.Line.Visible = msoFalse: SoftShadow body
    body.Name = p & "Body"
    Set lid = s.Shapes.AddShape(msoShapeRectangle, x, y + h * 0.2, w, h * 0.18)
    Paint lid, Darken(color, 0.12): lid.Line.Visible = msoFalse: SoftShadow lid
    lid.Name = p & "Lid"
    Set rib = s.Shapes.AddShape(msoShapeRectangle, x + w * 0.44, y + h * 0.2, w * 0.12, h * 0.8)
    Paint rib, gold: rib.Line.Visible = msoFalse
    rib.Name = p & "Ribbon"
    Set bowL = s.Shapes.AddShape(msoShapeOval, x + w * 0.27, y + h * 0.02, w * 0.22, h * 0.2)
    bowL.Fill.Visible = msoFalse: bowL.Line.ForeColor.RGB = gold: bowL.Line.Weight = h * 0.05
    bowL.Name = p & "BowL"
    Set bowR = s.Shapes.AddShape(msoShapeOval, x + w * 0.51, y + h * 0.02, w * 0.22, h * 0.2)
    bowR.Fill.Visible = msoFalse: bowR.Line.ForeColor.RGB = gold: bowR.Line.Weight = h * 0.05
    bowR.Name = p & "BowR"
    Set knot = s.Shapes.AddShape(msoShapeOval, x + w * 0.45, y + h * 0.13, w * 0.1, h * 0.1)
    knot.Fill.Solid: knot.Fill.ForeColor.RGB = RGB(255, 143, 0): knot.Line.Visible = msoFalse
    knot.Name = p & "Knot"
    Set badge = s.Shapes.AddShape(msoShapeOval, x + w / 2 - h * 0.16, y + h * 0.52, h * 0.32, h * 0.32)
    badge.Fill.Solid: badge.Fill.ForeColor.RGB = RGB(255, 255, 255)
    badge.Line.ForeColor.RGB = gold: badge.Line.Weight = 3
    StyleText badge, CStr(num), h * 0.17, BestText(RGB(255, 255, 255), RGB(255, 255, 255), color), th, True
    badge.TextFrame.MarginLeft = 0: badge.TextFrame.MarginRight = 0
    badge.Name = p & "Badge"
    Dim grp As Shape
    Set grp = s.Shapes.Range(Array(body.Name, lid.Name, rib.Name, bowL.Name, bowR.Name, knot.Name, badge.Name)).Group
    grp.Name = "CLG_Gift" & num
    Set AddGift = grp
End Function

' ---------------------------------------------------------------------------
'  3. HOP QUA BI MAT
' ---------------------------------------------------------------------------
Public Function GenHopQua(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, cols As Long, nr As Long, cx As Long, cy As Long
    Dim board As Slide, s As Slide, boxes() As Shape, b As Shape, ansBox As Shape, giftBox As Shape, btn As Shape, seq As Sequence
    Dim areaX As Single, areaY As Single, areaW As Single, areaH As Single, cw As Single, ch As Single, gap As Single
    Dim gift As String, txt As String

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenHopQua = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u h\u1ecfi."): Exit Function
    Next r
    n = rows.Count

    ' Bang chon hop qua
    Set board = NewGameSlide(th)
    AddTitleBar board, title, th
    Select Case n
        Case Is <= 4: cols = n
        Case Is <= 6: cols = 3
        Case Is <= 8: cols = 4
        Case 9: cols = 3
        Case Else: cols = 4
    End Select
    nr = Int((n + cols - 1) / cols)
    areaX = SW * 0.05: areaY = SH * 0.16: areaW = SW * 0.9: areaH = SH * 0.7
    gap = SW * 0.02
    cw = (areaW - gap * (cols - 1)) / cols
    ch = (areaH - gap * (nr - 1)) / nr
    If cw > ch * 1.4 Then cw = ch * 1.4
    ReDim boxes(1 To n)
    For i = 1 To n
        cx = (i - 1) Mod cols
        cy = Int((i - 1) / cols)
        Set b = AddGift(board, areaX + (areaW - (cw * cols + gap * (cols - 1))) / 2 + cx * (cw + gap), areaY + cy * (ch + gap), cw, ch, Palette(i - 1), i, th)
        Set boxes(i) = b
    Next i
    AddNextButton board, th
    AddTileCounter board, n, th

    ' Slide cau hoi cho tung hop
    i = 0
    For Each r In rows
        i = i + 1
        Set s = NewGameSlide(th)
        AddTitleBar s, TX(U("H\u1ed9p qu\u00e0 s\u1ed1 "), U("Gift ")) & i, th
        txt = CellAt(r, 0)
        AddBox s, SW * 0.06, SH * 0.16, SW * 0.88, SH * 0.36, th.Card, txt, FitFont(txt, SW * 0.84, SH * 0.36, FS(36), 14), th.Text, th, True, -1, Palette(i - 1)
        txt = CellAt(r, 1)
        If Len(txt) = 0 Then txt = TX(U("(Gi\u00e1o vi\u00ean nh\u1eadn x\u00e9t c\u00e2u tr\u1ea3 l\u1eddi)"), U("(Teacher checks the answer)"))
        Set ansBox = AddBox(s, SW * 0.06, SH * 0.56, SW * 0.56, SH * 0.16, th.Good, txt, FitFont(txt, SW * 0.52, SH * 0.16, FS(26), 11), th.OnPrimary, th)
        ansBox.Name = "CLG_Answer"
        gift = CellAt(r, 2)
        If Len(gift) = 0 Then gift = TX(U("M\u1ed9t tr\u00e0ng ph\u00e1o tay!"), U("A round of applause!"))
        Set giftBox = AddBox(s, SW * 0.66, SH * 0.53, SW * 0.28, SH * 0.22, RGB(255, 193, 7), gift, FitFont(gift, SW * 0.2, SH * 0.14, FS(22), 10), th.Text, th, True, msoShape12pointStar)
        giftBox.Name = "CLG_GiftReveal"

        Set btn = AddBox(s, SW * 0.06, SH * 0.86, SW * 0.2, SH * 0.1, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
        Set seq = NewSeq(s)
        TrigClick seq, btn, ansBox
        Set btn = AddBox(s, SW * 0.3, SH * 0.86, SW * 0.2, SH * 0.1, RGB(255, 160, 0), TX(U("M\u1ede QU\u00c0"), U("OPEN GIFT")), FS(20), th.OnPrimary, th)
        Set seq = NewSeq(s)
        TrigClick seq, btn, giftBox, False, msoAnimEffectZoom
        Set btn = AddBox(s, SW * 0.7, SH * 0.86, SW * 0.26, SH * 0.1, th.Accent, TX(U("\u25c4  V\u1ec1 b\u1ea3ng qu\u00e0"), U("\u25c4 Back to gifts")), FS(20), th.OnPrimary, th)
        LinkToSlide btn, board
        LinkTile board, boxes(i), i, s
    Next r
    GenHopQua = ""
End Function

' ---------------------------------------------------------------------------
'  4. O CHU
' ---------------------------------------------------------------------------
Private Function Compact(ByVal s As String) As String
    s = Replace(s, " ", "")
    s = Replace(s, vbTab, "")
    s = Replace(s, Chr(13), "")
    s = Replace(s, ChrW(160), "")
    Compact = UCase$(s)
End Function

Public Function GenOChu(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, j As Long, n As Long, maxK As Long, cols As Long
    Dim ans() As String, clue() As String, kpos() As Long, offs() As Long
    Dim kw As String, kwClue As String, built As String, bad As String
    Dim s As Slide, csz As Single, x0 As Single, y0 As Single, gridW As Single, gridH As Single
    Dim num As Shape, c As Shape, lt As Shape, cluePanel As Shape, seq As Sequence, first As Boolean
    Dim letters As Collection, lsh As Variant

    n = rows.Count
    ReDim ans(1 To n): ReDim clue(1 To n): ReDim kpos(1 To n): ReDim offs(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        clue(i) = CellAt(r, 0)
        ans(i) = Compact(CellAt(r, 1))
        If Len(ans(i)) = 0 Then GenOChu = U("H\u00e0ng ") & i & U(": ch\u01b0a c\u00f3 \u0111\u00e1p \u00e1n."): Exit Function
        If Not IsNumeric(CellAt(r, 2)) Then GenOChu = U("H\u00e0ng ") & i & U(": V\u1ecb tr\u00ed ch\u1eef kh\u00f3a ph\u1ea3i l\u00e0 m\u1ed9t s\u1ed1."): Exit Function
        kpos(i) = CLng(Val(CellAt(r, 2)))
        If kpos(i) < 1 Or kpos(i) > Len(ans(i)) Then GenOChu = U("H\u00e0ng ") & i & U(": V\u1ecb tr\u00ed ch\u1eef kh\u00f3a ph\u1ea3i t\u1eeb 1 \u0111\u1ebfn ") & Len(ans(i)) & U(" (s\u1ed1 ch\u1eef c\u00e1i c\u1ee7a \u0111\u00e1p \u00e1n).") : Exit Function
        If kpos(i) > maxK Then maxK = kpos(i)
        built = built & Mid$(ans(i), kpos(i), 1)
    Next r

    kw = Compact(CStr(opts(2)))
    kwClue = CStr(opts(3))
    If Len(kw) = 0 Then
        kw = built
    ElseIf kw <> built Then
        For i = 1 To n
            If i > Len(kw) Then
                bad = bad & TX(U(" h\u00e0ng "), U(" rows ")) & i
            ElseIf Mid$(kw, i, 1) <> Mid$(built, i, 1) Then
                bad = bad & TX(U(" h\u00e0ng "), U(" rows ")) & i
            End If
        Next i
        If Len(kw) <> n Then bad = bad & U(" (t\u1eeb kh\u00f3a c\u00f3 ") & Len(kw) & U(" ch\u1eef nh\u01b0ng c\u00f3 ") & n & U(" h\u00e0ng)")
        GenOChu = U("T\u1eeb kh\u00f3a ") & kw & U(" kh\u00f4ng kh\u1edbp v\u1edbi c\u00e1c ch\u1eef kh\u00f3a \u0111ang ch\u1ecdn (") & built & U("). Ki\u1ec3m tra:") & bad
        Exit Function
    End If

    cols = 0
    For i = 1 To n
        offs(i) = maxK - kpos(i)
        If offs(i) + Len(ans(i)) > cols Then cols = offs(i) + Len(ans(i))
    Next i
    If cols > 20 Then GenOChu = U("\u00d4 ch\u1eef qu\u00e1 r\u1ed9ng (") & cols & U(" c\u1ed9t). H\u00e3y r\u00fat ng\u1eafn \u0111\u00e1p \u00e1n ho\u1eb7c ch\u1ec9nh v\u1ecb tr\u00ed ch\u1eef kh\u00f3a."): Exit Function

    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    gridW = SW * 0.6: gridH = SH * 0.76
    csz = gridW / (cols + 1.3)
    If csz > gridH / n Then csz = gridH / n
    x0 = SW * 0.02 + csz * 1.25
    y0 = SH * 0.15 + (gridH - csz * n) / 2

    For i = 1 To n
        ' O chu va chu cai cua hang i
        Set letters = New Collection
        For j = 1 To Len(ans(i))
            Set c = s.Shapes.AddShape(msoShapeRectangle, x0 + (offs(i) + j - 1) * csz, y0 + (i - 1) * csz, csz * 0.96, csz * 0.96)
            c.Fill.Solid
            If j = kpos(i) Then c.Fill.ForeColor.RGB = RGB(255, 224, 130) Else c.Fill.ForeColor.RGB = th.Card
            c.Line.ForeColor.RGB = th.Primary
            c.Line.Weight = 1.5
            ' Gach chan mo: o chua mo van thay ro cho can dien
            With s.Shapes.AddLine(c.Left + csz * 0.22, c.Top + c.Height * 0.8, c.Left + c.Width - csz * 0.22, c.Top + c.Height * 0.8).Line
                .ForeColor.RGB = Mix(th.Primary, c.Fill.ForeColor.RGB, 0.55)
                .Weight = 2
            End With
            ' Dung hinh chu nhat trong suot (khong tu co theo chu) de chu nam giua o
            Set lt = s.Shapes.AddShape(msoShapeRectangle, c.Left, c.Top, c.Width, c.Height)
            lt.Fill.Visible = msoFalse
            lt.Line.Visible = msoFalse
            StyleText lt, Mid$(ans(i), j, 1), csz * 0.55, BestText(c.Fill.ForeColor.RGB, c.Fill.ForeColor.RGB, th.Text), th, True, ppAlignCenter
            lt.TextFrame.MarginLeft = 0: lt.TextFrame.MarginRight = 0: lt.TextFrame.MarginTop = 0: lt.TextFrame.MarginBottom = 0
            lt.Top = c.Top: lt.Height = c.Height
            lt.Name = "CLG_L" & i & "_" & j
            letters.Add lt
        Next j
        Set num = AddBox(s, x0 + offs(i) * csz - csz * 1.15, y0 + (i - 1) * csz + csz * 0.05, csz * 0.9, csz * 0.86, Palette(i - 1), CStr(i), csz * 0.5, RGB(255, 255, 255), th, True, msoShapeOval)
        num.Name = "CLG_Row" & i

        Dim t As String
        t = TX(U("H\u00e0ng "), U("Row ")) & i & " (" & Len(ans(i)) & TX(U(" ch\u1eef c\u00e1i)"), U(" letters)")) & vbCr & clue(i)
        Set cluePanel = AddBox(s, SW * 0.64, SH * 0.16, SW * 0.34, SH * 0.48, th.Card, t, FitFont(t, SW * 0.3, SH * 0.44, FS(26), 11), th.Text, th, True, -1, Palette(i - 1))
        cluePanel.Name = "CLG_Clue" & i

        ' Bam so lan 1: hien goi y. Lan 2: lat dap an + an goi y.
        Set seq = NewSeq(s)
        TrigClick seq, num, cluePanel
        first = True
        For Each lsh In letters
            If first Then
                TrigClick seq, num, lsh
                first = False
            Else
                TrigWith seq, lsh
            End If
        Next lsh
        TrigWith seq, cluePanel, True
        ' Bam vao goi y de dong goi y
        Set seq = NewSeq(s)
        TrigClick seq, cluePanel, cluePanel, True
    Next i

    ' Tu khoa
    Dim kwBtn As Shape, kwBox As Shape, kwCluePanel As Shape
    Set kwBtn = AddBox(s, SW * 0.64, SH * 0.68, SW * 0.34, SH * 0.1, th.Primary, TX(U("T\u1eea KH\u00d3A ("), U("KEYWORD (")) & Len(kw) & TX(U(" ch\u1eef)"), U(" letters)")), FS(22), th.OnPrimary, th)
    kwBtn.Name = "CLG_KeywordBtn"
    Set kwBox = AddBox(s, SW * 0.64, SH * 0.79, SW * 0.17, SH * 0.1, RGB(255, 193, 7), kw, FitFont(kw, SW * 0.16, SH * 0.1, FS(26), 10), th.Text, th)
    kwBox.Name = "CLG_Keyword"
    Set seq = NewSeq(s)
    If Len(kwClue) > 0 Then
        Set kwCluePanel = AddBox(s, SW * 0.64, SH * 0.16, SW * 0.34, SH * 0.48, th.Card, TX(U("G\u1ee3i \u00fd t\u1eeb kh\u00f3a:"), U("Keyword hint:")) & vbCr & kwClue, FitFont(kwClue, SW * 0.3, SH * 0.4, FS(26), 11), th.Text, th, True, -1, th.Primary)
        kwCluePanel.Name = "CLG_KeywordClue"
        TrigClick seq, kwBtn, kwCluePanel
        TrigClick seq, kwBtn, kwBox, False, msoAnimEffectZoom
        TrigWith seq, kwCluePanel, True
        Set seq = NewSeq(s)
        TrigClick seq, kwCluePanel, kwCluePanel, True
    Else
        TrigClick seq, kwBtn, kwBox, False, msoAnimEffectZoom
    End If
    AddNextButton s, th
    GenOChu = ""
End Function

' ---------------------------------------------------------------------------
'  5. MANH GHEP BI AN
' ---------------------------------------------------------------------------
Public Function GenManhGhep(ByVal inS As Slide, ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, cols As Long, nr As Long, total As Long
    Dim pic As Shape, img As Shape, s As Slide, answerText As String
    Dim ax As Single, ay As Single, aw As Single, ah As Single, pw As Single, ph As Single
    Dim pieces() As Shape, q As Shape, a As Shape, btn As Shape, cap As Shape, seq As Sequence, txt As String

    n = rows.Count
    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenManhGhep = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u h\u1ecfi."): Exit Function
    Next r
    answerText = CStr(opts(2))
    Set pic = FindPicture(inS)
    If pic Is Nothing And Len(answerText) = 0 Then
        GenManhGhep = U("H\u00e3y d\u00e1n m\u1ed9t b\u1ee9c \u1ea3nh v\u00e0o slide nh\u1eadp li\u1ec7u, ho\u1eb7c \u0111i\u1ec1n \u00f4 \u0110\u00e1p \u00e1n b\u1ee9c \u1ea3nh.")
        Exit Function
    End If

    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    ax = SW * 0.03: ay = SH * 0.15: aw = SW * 0.6: ah = SH * 0.8

    If Not pic Is Nothing Then
        pic.Copy
        Set img = s.Shapes.Paste.Item(1)
        img.LockAspectRatio = msoTrue
        img.Width = aw
        If img.Height > ah Then img.Height = ah
        img.Left = ax + (aw - img.Width) / 2
        img.Top = ay + (ah - img.Height) / 2
    Else
        Set img = AddBox(s, ax, ay, aw, ah, th.Card, answerText, FitFont(answerText, aw * 0.9, ah * 0.9, FS(60), 20), th.Primary, th, True, -1, th.Primary)
    End If
    img.Name = "CLG_Picture"

    cols = Int(Sqr(n) + 0.999)
    nr = Int((n + cols - 1) / cols)
    total = cols * nr
    pw = img.Width / cols: ph = img.Height / nr
    ReDim pieces(1 To total)
    For i = 1 To total
        Set pieces(i) = s.Shapes.AddShape(msoShapeRectangle, img.Left + ((i - 1) Mod cols) * pw, img.Top + Int((i - 1) / cols) * ph, pw, ph)
        With pieces(i)
            .Line.Visible = msoTrue
            .Line.ForeColor.RGB = RGB(255, 255, 255)
            .Line.Weight = 3
            .Name = "CLG_Piece" & i
        End With
        Paint pieces(i), Palette(i - 1)
        If i <= n Then
            StyleText pieces(i), CStr(i), FS(40), BestText(GradTop(Palette(i - 1)), GradBottom(Palette(i - 1)), RGB(255, 255, 255)), th, True
        Else
            StyleText pieces(i), "?", FS(40), BestText(GradTop(Palette(i - 1)), GradBottom(Palette(i - 1)), RGB(255, 255, 255)), th, True
        End If
    Next i

    i = 0
    For Each r In rows
        i = i + 1
        txt = TX(U("M\u1ea3nh "), U("Piece ")) & i & ":" & vbCr & CellAt(r, 0)
        Set q = AddBox(s, SW * 0.66, SH * 0.15, SW * 0.32, SH * 0.3, th.Card, txt, FitFont(txt, SW * 0.28, SH * 0.28, FS(24), 10), th.Text, th, True, -1, Palette(i - 1))
        q.Name = "CLG_Question" & i
        txt = CellAt(r, 1)
        If Len(txt) = 0 Then txt = TX(U("(Gi\u00e1o vi\u00ean nh\u1eadn x\u00e9t)"), U("(Teacher checks)"))
        Set a = AddBox(s, SW * 0.66, SH * 0.47, SW * 0.32, SH * 0.12, th.Good, txt, FitFont(txt, SW * 0.3, SH * 0.12, FS(22), 10), th.OnPrimary, th)
        a.Name = "CLG_Answer" & i
        ' Bam manh -> hien cau hoi
        Set seq = NewSeq(s)
        TrigClick seq, pieces(i), q
        ' Bam cau hoi lan 1 -> hien dap an; lan 2 -> dong cau hoi va lat manh
        Set seq = NewSeq(s)
        TrigClick seq, q, a
        TrigClick seq, q, a, True
        TrigWith seq, q, True
        TrigWith seq, pieces(i), True
    Next r

    Set btn = AddBox(s, SW * 0.66, SH * 0.62, SW * 0.32, SH * 0.09, th.Primary, TX(U("\u0110O\u00c1N H\u00ccNH"), U("GUESS THE PICTURE")), FS(22), th.OnPrimary, th)
    btn.Name = "CLG_RevealAll"
    Set seq = NewSeq(s)
    TrigClick seq, btn, pieces(1), True
    For i = 2 To total
        TrigWith seq, pieces(i), True
    Next i
    If Len(answerText) > 0 And Not pic Is Nothing Then
        Set cap = AddBox(s, SW * 0.66, SH * 0.73, SW * 0.32, SH * 0.12, RGB(255, 193, 7), answerText, FitFont(answerText, SW * 0.3, SH * 0.12, FS(24), 10), th.Text, th)
        cap.Name = "CLG_PictureAnswer"
        TrigWith seq, cap, False, msoAnimEffectZoom
    End If
    AddNextButton s, th
    GenManhGhep = ""
End Function

' ---------------------------------------------------------------------------
'  6. LAT THE TRI NHO
' ---------------------------------------------------------------------------
Public Function GenLatThe(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, c As Long, cols As Long, nr As Long, p As Long
    Dim texts() As String, pairOf() As Long, order() As Long
    Dim s As Slide, face As Shape, cover As Shape, cover2 As Shape, seq As Sequence
    Dim ax As Single, ay As Single, aw As Single, ah As Single, cw As Single, ch As Single, gap As Single, x As Single, y As Single

    n = rows.Count
    c = n * 2
    ReDim texts(1 To c): ReDim pairOf(1 To c): ReDim order(1 To c)
    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Or Len(CellAt(r, 1)) = 0 Then GenLatThe = U("D\u00f2ng ") & i & U(": c\u1ea7n nh\u1eadp \u0111\u1ee7 hai th\u1ebb."): Exit Function
        texts(2 * i - 1) = CellAt(r, 0): pairOf(2 * i - 1) = i
        texts(2 * i) = CellAt(r, 1): pairOf(2 * i) = i
    Next r
    For i = 1 To c
        order(i) = i
    Next i
    ShuffleLongs order

    Select Case c
        Case Is <= 4: cols = c
        Case Is <= 6: cols = 3
        Case Is <= 16: cols = 4
        Case Else: cols = 5
    End Select
    nr = Int((c + cols - 1) / cols)

    Set s = NewGameSlide(th)
    AddTitleBar s, title, th, TX(U("T\u00ecm "), U("Find ")) & n & TX(U(" c\u1eb7p"), U(" pairs"))
    ax = SW * 0.04: ay = SH * 0.15: aw = SW * 0.92: ah = SH * 0.71
    gap = SW * 0.015
    cw = (aw - gap * (cols - 1)) / cols
    ch = (ah - gap * (nr - 1)) / nr
    For i = 1 To c
        p = order(i)
        x = ax + ((i - 1) Mod cols) * (cw + gap)
        y = ay + Int((i - 1) / cols) * (ch + gap)
        Set face = AddBox(s, x, y, cw, ch, th.Card, texts(p), FitFont(texts(p), cw * 0.9, ch * 0.9, FS(28), 10), th.Text, th, True, -1, th.Primary)
        face.Name = "CLG_Face" & i
        Set cover = AddBox(s, x, y, cw, ch, Palette(i - 1), "?" & vbCr & CStr(i), FS(30), RGB(255, 255, 255), th)
        cover.Name = "CLG_Cover" & i
        Set cover2 = AddBox(s, x, y, cw, ch, Palette(i - 1), "?" & vbCr & CStr(i), FS(30), RGB(255, 255, 255), th)
        cover2.Name = "CLG_CoverBack" & i
        ' Bam bia lan dau -> lat the
        Set seq = NewSeq(s)
        TrigClick seq, cover, cover, True
        ' Bam mat the -> up lai (bang bia thu hai)
        Set seq = NewSeq(s)
        TrigClick seq, face, cover2
        ' Bam bia thu hai -> lat lai
        Set seq = NewSeq(s)
        TrigClick seq, cover2, cover2, True
    Next i
    AddLabel s, SW * 0.04, SH * 0.88, SW * 0.7, SH * 0.09, TX(U("B\u1ea5m v\u00e0o th\u1ebb \u0111\u1ec3 l\u1eadt. Hai th\u1ebb kh\u00f4ng kh\u1edbp: b\u1ea5m v\u00e0o th\u1ebb \u0111\u1ec3 \u00fap l\u1ea1i."), U("Click a card to flip it. If two cards do not match, click them to flip them back.")), FS(14), th.Text, th, False, ppAlignLeft
    AddNextButton s, th
    GenLatThe = ""
End Function
