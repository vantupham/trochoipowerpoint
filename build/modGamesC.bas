Attribute VB_Name = "modGamesC"
' ===========================================================================
'  Tro choi lop hoc - Giai doan 2, nhom do vui va tu vung (KHONG can macro)
'  Bang o diem, Ai nhanh hon, Dien tu, Hai qua, Xep chu, Doan chu cai,
'  The ghi nho
' ===========================================================================
Option Explicit

' ---------------------------------------------------------------------------
'  Tien ich chung
' ---------------------------------------------------------------------------
' Tach chuoi thanh tung ky tu hien thi (gop dau thanh to hop vao chu cai truoc)
Public Function Glyphs(ByVal s As String) As Collection
    Dim c As New Collection, i As Long, ch As String, cur As String, code As Long
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        code = AscW(ch) And &HFFFF&
        If code >= &H300 And code <= &H36F And Len(cur) > 0 Then
            cur = cur & ch
        Else
            If Len(cur) > 0 Then c.Add cur
            cur = ch
        End If
    Next i
    If Len(cur) > 0 Then c.Add cur
    Set Glyphs = c
End Function

' Chu cai goc cua mot ky tu (bo dau): "A".."Z" hoac "D"; "" neu khong phai chu cai
Public Function BaseLetter(ByVal ch As String) As String
    Dim c1 As String, code As Long
    c1 = Left$(ch, 1)
    If Len(c1) = 0 Then Exit Function
    If InStr(1, U("a\u00e0\u00e1\u1ea3\u00e3\u1ea1\u0103\u1eb1\u1eaf\u1eb3\u1eb5\u1eb7\u00e2\u1ea7\u1ea5\u1ea9\u1eab\u1eadA\u00c0\u00c1\u1ea2\u00c3\u1ea0\u0102\u1eb0\u1eae\u1eb2\u1eb4\u1eb6\u00c2\u1ea6\u1ea4\u1ea8\u1eaa\u1eac"), c1, vbBinaryCompare) > 0 Then BaseLetter = "A": Exit Function
    If InStr(1, U("e\u00e8\u00e9\u1ebb\u1ebd\u1eb9\u00ea\u1ec1\u1ebf\u1ec3\u1ec5\u1ec7E\u00c8\u00c9\u1eba\u1ebc\u1eb8\u00ca\u1ec0\u1ebe\u1ec2\u1ec4\u1ec6"), c1, vbBinaryCompare) > 0 Then BaseLetter = "E": Exit Function
    If InStr(1, U("i\u00ec\u00ed\u1ec9\u0129\u1ecbI\u00cc\u00cd\u1ec8\u0128\u1eca"), c1, vbBinaryCompare) > 0 Then BaseLetter = "I": Exit Function
    If InStr(1, U("o\u00f2\u00f3\u1ecf\u00f5\u1ecd\u00f4\u1ed3\u1ed1\u1ed5\u1ed7\u1ed9\u01a1\u1edd\u1edb\u1edf\u1ee1\u1ee3O\u00d2\u00d3\u1ece\u00d5\u1ecc\u00d4\u1ed2\u1ed0\u1ed4\u1ed6\u1ed8\u01a0\u1edc\u1eda\u1ede\u1ee0\u1ee2"), c1, vbBinaryCompare) > 0 Then BaseLetter = "O": Exit Function
    If InStr(1, U("u\u00f9\u00fa\u1ee7\u0169\u1ee5\u01b0\u1eeb\u1ee9\u1eed\u1eef\u1ef1U\u00d9\u00da\u1ee6\u0168\u1ee4\u01af\u1eea\u1ee8\u1eec\u1eee\u1ef0"), c1, vbBinaryCompare) > 0 Then BaseLetter = "U": Exit Function
    If InStr(1, U("y\u1ef3\u00fd\u1ef7\u1ef9\u1ef5Y\u1ef2\u00dd\u1ef6\u1ef8\u1ef4"), c1, vbBinaryCompare) > 0 Then BaseLetter = "Y": Exit Function
    If c1 = U("\u0111") Or c1 = U("\u0110") Then BaseLetter = U("\u0110"): Exit Function
    code = AscW(c1)
    If code >= 97 And code <= 122 Then code = code - 32
    If code >= 65 And code <= 90 Then BaseLetter = Chr(code)
End Function

Private Function IsBlankGlyph(ByVal g As String) As Boolean
    IsBlankGlyph = (g = " " Or g = ChrW(160) Or g = vbTab)
End Function

' Hieu ung voi kieu kich hoat tuy chon
Public Function AddFx(ByVal seq As Sequence, ByVal target As Shape, ByVal effectId As Long, ByVal trig As Long, _
                      ByVal isExit As Boolean, ByVal dur As Single, Optional ByVal trigShape As Shape = Nothing) As Effect
    Dim eff As Effect
    Set eff = seq.AddEffect(Shape:=target, effectId:=effectId, trigger:=trig)
    If Not trigShape Is Nothing Then
        eff.Timing.TriggerType = msoAnimTriggerOnShapeClick
        eff.Timing.TriggerShape = trigShape
    End If
    eff.Timing.Duration = dur
    If isExit Then eff.Exit = msoTrue
    Set AddFx = eff
End Function

' Nut "Ve bang" / quay lai slide
Private Function AddBackButton(ByVal s As Slide, ByVal target As Slide, ByVal caption As String, ByRef th As ThemeT) As Shape
    Dim b As Shape
    Set b = AddBox(s, SW * 0.7, SH * 0.86, SW * 0.26, SH * 0.1, th.Accent, caption, FS(20), th.OnPrimary, th)
    b.Name = "CLG_Back"
    LinkToSlide b, target
    Set AddBackButton = b
End Function

Private Function AddPrevButton(ByVal s As Slide, ByRef th As ThemeT) As Shape
    Dim b As Shape
    Set b = AddBox(s, SW * 0.64, SH * 0.88, SW * 0.16, SH * 0.09, th.Card, TX(U("\u25c4  Tr\u01b0\u1edbc"), U("\u25c4 Back")), FS(18), th.Text, th, True, -1, th.Accent)
    b.Name = "CLG_Prev"
    b.ActionSettings(ppMouseClick).Action = ppActionPreviousSlide
    Set AddPrevButton = b
End Function

' Mot slide cau hoi co nut DAP AN va nut quay ve (dung cho Bang o diem, Hai qua)
Private Function AddQuestionSlide(ByVal header As String, ByVal q As String, ByVal a As String, ByVal color As Long, _
                                  ByVal board As Slide, ByVal backCaption As String, ByRef th As ThemeT) As Slide
    Dim s As Slide, ansBox As Shape, btn As Shape, seq As Sequence
    Set s = NewGameSlide(th)
    AddTitleBar s, header, th
    AddBox s, SW * 0.06, SH * 0.16, SW * 0.88, SH * 0.4, th.Card, q, FitFont(q, SW * 0.84, SH * 0.4, FS(38), 14), th.Text, th, True, -1, color
    If Len(a) = 0 Then a = TX(U("(Gi\u00e1o vi\u00ean nh\u1eadn x\u00e9t c\u00e2u tr\u1ea3 l\u1eddi)"), U("(Teacher checks the answer)"))
    Set ansBox = AddBox(s, SW * 0.06, SH * 0.6, SW * 0.88, SH * 0.2, th.Good, a, FitFont(a, SW * 0.84, SH * 0.2, FS(32), 12), th.OnPrimary, th)
    ansBox.Name = "CLG_Answer"
    Set btn = AddBox(s, SW * 0.06, SH * 0.86, SW * 0.22, SH * 0.1, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
    btn.Name = "CLG_ShowAnswer"
    Set seq = NewSeq(s)
    TrigClick seq, btn, ansBox, False, msoAnimEffectZoom
    AddBackButton s, board, backCaption, th
    Set AddQuestionSlide = s
End Function

' Slide ket thuc vua tao (AddEndSlide chen tai gAt - 1)
Private Function LastAddedSlide() As Slide
    Set LastAddedSlide = ActivePresentation.Slides(gAt - 1)
End Function

' ---------------------------------------------------------------------------
'  9. BANG O DIEM
' ---------------------------------------------------------------------------
Public Function GenBangO(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, k As Long, n As Long, nT As Long, maxRank As Long
    Dim tName(1 To 5) As String, tCount(1 To 5) As Long, rowT() As Long, rowRank() As Long, pts() As String
    Dim topic As String, board As Slide, endS As Slide, s As Slide, cells() As Shape, b As Shape
    Dim areaX As Single, areaY As Single, areaW As Single, areaH As Single, gap As Single, colW As Single, headH As Single, cellH As Single
    Dim found As Long

    n = rows.Count
    ReDim rowT(1 To n): ReDim rowRank(1 To n): ReDim pts(1 To n): ReDim cells(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 2)) = 0 Then GenBangO = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u h\u1ecfi."): Exit Function
        topic = CellAt(r, 0)
        If Len(topic) = 0 Then topic = TX(U("C\u00e2u h\u1ecfi"), U("Question"))
        found = 0
        For k = 1 To nT
            If Norm(tName(k)) = Norm(topic) Then found = k: Exit For
        Next k
        If found = 0 Then
            If nT = 5 Then GenBangO = U("B\u1ea3ng \u00f4 \u0111i\u1ec3m ch\u1ec9 c\u00f3 t\u1ed1i \u0111a 5 ch\u1ee7 \u0111\u1ec1 (d\u00f2ng ") & i & ").": Exit Function
            nT = nT + 1
            tName(nT) = topic
            found = nT
        End If
        tCount(found) = tCount(found) + 1
        If tCount(found) > 5 Then GenBangO = U("Ch\u1ee7 \u0111\u1ec1 ") & topic & U(" c\u00f3 qu\u00e1 5 c\u00e2u h\u1ecfi."): Exit Function
        rowT(i) = found
        rowRank(i) = tCount(found)
        pts(i) = CellAt(r, 1)
        If Len(pts(i)) = 0 Then pts(i) = CStr(100 * rowRank(i))
        If tCount(found) > maxRank Then maxRank = tCount(found)
    Next r

    Set board = NewGameSlide(th)
    AddTitleBar board, title, th
    areaX = SW * 0.04: areaY = SH * 0.15: areaW = SW * 0.92: areaH = SH * 0.7
    gap = SW * 0.012
    colW = (areaW - gap * (nT - 1)) / nT
    headH = SH * 0.12
    cellH = (areaH - headH - gap * maxRank) / maxRank
    If cellH > SH * 0.13 Then cellH = SH * 0.13
    For k = 1 To nT
        Set b = AddBox(board, areaX + (k - 1) * (colW + gap), areaY, colW, headH, Palette(k - 1), tName(k), FitFont(tName(k), colW * 0.92, headH, FS(24), 10), RGB(255, 255, 255), th)
        b.Name = "CLG_Topic" & k
    Next k
    For i = 1 To n
        k = rowT(i)
        Set b = AddBox(board, areaX + (k - 1) * (colW + gap), areaY + headH + gap + (rowRank(i) - 1) * (cellH + gap), colW, cellH, th.Card, pts(i), FitFont(pts(i), colW * 0.9, cellH, FS(34), 12), Palette(k - 1), th, True, -1, Palette(k - 1))
        b.Name = "CLG_Cell" & i
        Set cells(i) = b
    Next i
    Set b = AddBox(board, SW * 0.82, SH * 0.88, SW * 0.16, SH * 0.09, th.Accent, TX(U("K\u1ebft th\u00fac  \u25ba"), U("Finish \u25ba")), FS(18), th.OnPrimary, th)
    b.Name = "CLG_Finish"
    AddTileCounter board, n, th

    i = 0
    For Each r In rows
        i = i + 1
        Set s = AddQuestionSlide(tName(rowT(i)) & U("  \u00b7  ") & pts(i), CellAt(r, 2), CellAt(r, 3), Palette(rowT(i) - 1), board, TX(U("\u25c4  V\u1ec1 b\u1ea3ng"), U("\u25c4 Back to board")), th)
        LinkTile board, cells(i), i, s
    Next r
    AddEndSlide title, th
    Set endS = LastAddedSlide()
    LinkToSlide b, endS
    GenBangO = ""
End Function

' ---------------------------------------------------------------------------
'  10. AI NHANH HON (cau hoi tinh gio)
' ---------------------------------------------------------------------------
Public Function GenNhanh(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, defSec As Long, sec As Long, v As String, q As String, a As String
    Dim s As Slide, track As Shape, bar As Shape, startBtn As Shape, timeUp As Shape, ansBox As Shape, btn As Shape, lbl As Shape
    Dim seq As Sequence, eff As Effect

    v = Trim$(CStr(opts(2)))
    If Len(v) = 0 Then v = "15"
    If Not IsNumeric(v) Then GenNhanh = U("S\u1ed1 gi\u00e2y m\u1eb7c \u0111\u1ecbnh ph\u1ea3i l\u00e0 m\u1ed9t s\u1ed1."): Exit Function
    defSec = CLng(Val(v))
    ' Ban 1.8: kieu dong ho (1 = thanh ngang, 2 = vong tron; bai cu khong co dong nay: thanh ngang)
    Dim ring As Boolean
    If UBound(opts) >= 3 Then ring = (ChoiceIndex(CStr(opts(3)), Split(U("Thanh ngang|V\u00f2ng tr\u00f2n"), "|")) = 2)
    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenNhanh = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u h\u1ecfi."): Exit Function
        v = CellAt(r, 2)
        If Len(v) > 0 And Not IsNumeric(v) Then GenNhanh = U("D\u00f2ng ") & i & U(": s\u1ed1 gi\u00e2y ph\u1ea3i l\u00e0 m\u1ed9t s\u1ed1."): Exit Function
    Next r

    n = rows.Count
    AddIntroSlide title, TX(U("M\u1ed7i c\u00e2u h\u1ecfi c\u00f3 th\u1eddi gian gi\u1edbi h\u1ea1n." & vbCr & "Gi\u00e1o vi\u00ean b\u1ea5m B\u1eaeT \u0110\u1ea6U, \u0111\u1ed3ng h\u1ed3 ch\u1ea1y v\u00e0 s\u1ed1 gi\u00e2y gi\u1ea3m d\u1ea7n." & vbCr & "H\u00e3y tr\u1ea3 l\u1eddi tr\u01b0\u1edbc khi H\u1ebeT GI\u1edc!"), U("Each question has a time limit." & vbCr & "The teacher clicks START; the clock runs and the seconds count down." & vbCr & "Answer before TIME'S UP!")), th
    i = 0
    For Each r In rows
        i = i + 1
        q = CellAt(r, 0): a = CellAt(r, 1)
        v = CellAt(r, 2)
        If Len(v) > 0 Then sec = CLng(Val(v)) Else sec = defSec
        If sec < 3 Then sec = 3
        If sec > 600 Then sec = 600

        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("C\u00e2u "), U("Question ")) & i & "/" & n
        If ring Then
            AddBox s, SW * 0.06, SH * 0.15, SW * 0.66, SH * 0.44, th.Card, q, FitFont(q, SW * 0.62, SH * 0.42, FS(36), 14), th.Text, th, True, -1, th.Primary
            ' Dong ho vong tron: dia mau bi quet dan theo chieu kim dong ho (hieu ung Wheel)
            Dim cxT As Single, cyT As Single, rT As Single, hole As Shape
            rT = SH * 0.2: cxT = SW * 0.845: cyT = SH * 0.37
            Set track = s.Shapes.AddShape(msoShapeOval, cxT - rT, cyT - rT, rT * 2, rT * 2)
            track.Fill.Solid: track.Fill.ForeColor.RGB = Mix(th.Card, RGB(158, 158, 158), 0.35)
            track.Line.Visible = msoFalse
            track.Name = "CLG_TimerTrack"
            Set bar = s.Shapes.AddShape(msoShapeOval, cxT - rT, cyT - rT, rT * 2, rT * 2)
            bar.Fill.Solid: bar.Fill.ForeColor.RGB = th.Accent
            bar.Line.Visible = msoFalse
            bar.Name = "CLG_TimerBar"
            Set hole = s.Shapes.AddShape(msoShapeOval, cxT - rT * 0.72, cyT - rT * 0.72, rT * 1.44, rT * 1.44)
            hole.Fill.Solid: hole.Fill.ForeColor.RGB = th.Card
            hole.Line.Visible = msoFalse
            hole.Name = "CLG_TimerHole"
            Set lbl = TimerNum(s, cxT - rT * 0.72, cyT - rT * 0.72, rT * 1.44, rT * 1.44, sec, sec, True, rT, th)
            lbl.Name = "CLG_TimerLabel"
        Else
            AddBox s, SW * 0.06, SH * 0.15, SW * 0.88, SH * 0.36, th.Card, q, FitFont(q, SW * 0.84, SH * 0.36, FS(36), 14), th.Text, th, True, -1, th.Primary
            ' Thanh thoi gian
            Set track = s.Shapes.AddShape(msoShapeRoundedRectangle, SW * 0.06, SH * 0.55, SW * 0.72, SH * 0.07)
            track.Fill.Solid: track.Fill.ForeColor.RGB = Mix(th.Card, RGB(158, 158, 158), 0.35)
            track.Line.Visible = msoFalse: track.Adjustments(1) = 0.5
            track.Name = "CLG_TimerTrack"
            Set bar = s.Shapes.AddShape(msoShapeRoundedRectangle, SW * 0.06, SH * 0.55, SW * 0.72, SH * 0.07)
            bar.Fill.Solid: bar.Fill.ForeColor.RGB = th.Accent
            bar.Line.Visible = msoFalse: bar.Adjustments(1) = 0.5
            bar.Name = "CLG_TimerBar"
            Set lbl = AddBox(s, SW * 0.8, SH * 0.535, SW * 0.14, SH * 0.1, th.Card, "", FS(22), th.Text, th, True, -1, th.Accent)
            lbl.Name = "CLG_TimerBox"
            Set lbl = TimerNum(s, SW * 0.8, SH * 0.535, SW * 0.14, SH * 0.1, sec, sec, False, 0, th)
            lbl.Name = "CLG_TimerLabel"
        End If

        Set startBtn = AddBox(s, SW * 0.06, SH * 0.67, SW * 0.24, SH * 0.12, th.Good, TX(U("\u25b6  B\u1eaeT \u0110\u1ea6U"), U("\u25b6 START")), FS(24), th.OnPrimary, th)
        startBtn.Name = "CLG_Start"
        Set timeUp = AddBox(s, SW * 0.34, SH * 0.64, SW * 0.32, SH * 0.18, th.Bad, TX(U("H\u1ebeT GI\u1edc!"), U("TIME'S UP!")), FS(36), th.OnPrimary, th, True, msoShape12pointStar)
        timeUp.Name = "CLG_TimeUp"
        If Len(a) = 0 Then a = TX(U("(Gi\u00e1o vi\u00ean nh\u1eadn x\u00e9t c\u00e2u tr\u1ea3 l\u1eddi)"), U("(Teacher checks the answer)"))
        Set ansBox = AddBox(s, SW * 0.06, SH * 0.67, SW * 0.6, SH * 0.15, th.Good, a, FitFont(a, SW * 0.56, SH * 0.15, FS(28), 11), th.OnPrimary, th)
        ansBox.Name = "CLG_Answer"

        ' BAT DAU: thanh thoi gian rut dan tu phai sang trai trong "sec" giay, roi hien HET GIO
        Set seq = NewSeq(s)
        If ring Then
            Set eff = TrigClick(seq, startBtn, bar, True, msoAnimEffectWheel)
            eff.Timing.Duration = sec
        Else
            Set eff = TrigClick(seq, startBtn, bar, True, msoAnimEffectWipe)
            eff.Timing.Duration = sec
            On Error Resume Next
            eff.EffectParameters.Direction = msoAnimDirectionRight
            On Error GoTo 0
        End If
        ' Ban 3.6: so giay giam dan (moi so mot hinh, hien / an dung giay), roi HET GIO
        If ring Then
            AddCountdown s, seq, lbl, cxT - rT * 0.72, cyT - rT * 0.72, rT * 1.44, rT * 1.44, sec, True, rT, th
        Else
            AddCountdown s, seq, lbl, SW * 0.8, SH * 0.535, SW * 0.14, SH * 0.1, sec, False, 0, th
        End If
        Set eff = TrigWith(seq, timeUp, False, msoAnimEffectZoom)
        eff.Timing.TriggerDelayTime = sec

        Set btn = AddBox(s, SW * 0.7, SH * 0.67, SW * 0.24, SH * 0.12, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(22), th.OnPrimary, th)
        btn.Name = "CLG_ShowAnswer"
        If gCharOn Then DrawKid s, SW * 0.5, SH * 0.985, SH * 0.15, TeamColor(i - 1), "RUN", i, 1, "CLG_Runner"
        Set seq = NewSeq(s)
        TrigClick seq, btn, timeUp, True
        TrigWith seq, ansBox, False, msoAnimEffectZoom
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenNhanh = ""
End Function

' Ban 3.6: o so giay, chu nam chinh giua (khung trong suot, can giua ca hai chieu)
Private Function TimerNum(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                          ByVal v As Long, ByVal total As Long, ByVal ring As Boolean, ByVal rT As Single, ByRef th As ThemeT) As Shape
    Dim b As Shape, col As Long, txt As String
    col = th.Text
    If v <= 5 And total > 5 Then col = th.Bad
    Set b = s.Shapes.AddShape(msoShapeRectangle, x, y, w, h)
    b.Fill.Visible = msoFalse
    b.Line.Visible = msoFalse
    b.Shadow.Visible = msoFalse
    If ring Then
        txt = CStr(v) & vbCr & TX(U("gi\u00e2y"), U("sec"))
    Else
        txt = CStr(v) & TX(U(" gi\u00e2y"), U(" s"))
    End If
    StyleText b, txt, IIf(ring, rT * 0.62, FS(22)), col, th, True, ppAlignCenter
    With b.TextFrame
        .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
    End With
    b.TextFrame.TextRange.ParagraphFormat.SpaceBefore = 0
    b.TextFrame.TextRange.ParagraphFormat.SpaceAfter = 0
    If ring Then
        b.TextFrame.TextRange.ParagraphFormat.SpaceWithin = 0.85
        b.TextFrame.TextRange.Paragraphs(2).Font.Size = rT * 0.17
        b.TextFrame.TextRange.Paragraphs(2).Font.Bold = msoFalse
    End If
    Set TimerNum = b
End Function

' So giay giam dan khi bam BAT DAU: so dau (first) an sau mot nhip, moi so sau hien
' roi an dung luc (cung luc voi lan bam, co do tre). Qua 120 giay thi nhay 5 giay mot lan
Private Sub AddCountdown(ByVal s As Slide, ByVal seq As Sequence, ByVal first As Shape, ByVal x As Single, ByVal y As Single, _
                         ByVal w As Single, ByVal h As Single, ByVal sec As Long, ByVal ring As Boolean, ByVal rT As Single, ByRef th As ThemeT)
    Dim stp As Long, t As Long, v As Long, b As Shape
    stp = 1
    If sec > 120 Then stp = 5
    If sec > 300 Then stp = 10
    CDAdd seq, first, True, stp
    t = stp
    Do While t <= sec
        v = sec - t
        Set b = TimerNum(s, x, y, w, h, v, sec, ring, rT, th)
        b.Name = "CLG_TimerNum" & v
        ' Hinh da hien bang hieu ung xuat hien: luc dau an
        CDAdd seq, b, False, t
        If v > 0 Then
            If t + stp > sec Then CDAdd seq, b, True, sec Else CDAdd seq, b, True, t + stp
            ' So cuoi (le) an dung luc het gio, so 0 hien ngay sau do
            If t + stp > sec And v > 0 Then
                Set b = TimerNum(s, x, y, w, h, 0, sec, ring, rT, th)
                b.Name = "CLG_TimerNum0"
                CDAdd seq, b, False, sec
            End If
        End If
        t = t + stp
    Loop
End Sub

' Hien / an tuc thi, cung luc voi lan bam, tre delaySec giay
Private Sub CDAdd(ByVal seq As Sequence, ByVal target As Shape, ByVal isExit As Boolean, ByVal delaySec As Single)
    Dim eff As Effect
    Set eff = seq.AddEffect(Shape:=target, effectId:=msoAnimEffectAppear, trigger:=msoAnimTriggerWithPrevious)
    If isExit Then eff.Exit = msoTrue
    On Error Resume Next
    eff.Timing.TriggerDelayTime = delaySec
End Sub

' ---------------------------------------------------------------------------
'  11. DIEN TU CON THIEU
' ---------------------------------------------------------------------------
' Tim cho trong "___" (tu 2 dau gach duoi tro len). Tra ve vi tri (1-based) va do dai
Private Function FindBlank(ByVal s As String, ByRef blen As Long) As Long
    Dim p As Long, q As Long
    p = InStr(1, s, "__")
    If p = 0 Then
        p = InStr(1, s, "...")
        If p = 0 Then p = InStr(1, s, ChrW(8230))
        If p = 0 Then Exit Function
        q = p
        Do While q <= Len(s)
            If Mid$(s, q, 1) <> "." And Mid$(s, q, 1) <> ChrW(8230) Then Exit Do
            q = q + 1
        Loop
    Else
        q = p
        Do While q <= Len(s)
            If Mid$(s, q, 1) <> "_" Then Exit Do
            q = q + 1
        Loop
    End If
    blen = q - p
    FindBlank = p
End Function

Public Function GenDienTu(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, k As Long, n As Long, cnt As Long, p As Long, blen As Long
    Dim sent As String, shown As String, filled As String, word As String, txt As String
    Dim s As Slide, card As Shape, filledBox As Shape, opt As Shape, ov As Shape, seq As Sequence
    Dim words(0 To 3) As String, order() As Long, x As Single, y As Single, ow As Single, oh As Single, fs1 As Single
    Dim drag As Boolean, mode As String, btn As Shape

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenDienTu = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u."): Exit Function
        If Len(CellAt(r, 1)) = 0 Then GenDienTu = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 t\u1eeb \u0111\u00fang."): Exit Function
        If Len(CellAt(r, 2)) + Len(CellAt(r, 3)) + Len(CellAt(r, 4)) = 0 Then GenDienTu = U("D\u00f2ng ") & i & U(": c\u1ea7n \u00edt nh\u1ea5t m\u1ed9t t\u1eeb sai \u0111\u1ec3 h\u1ecdc sinh l\u1ef1a ch\u1ecdn."): Exit Function
    Next r

    n = rows.Count
    drag = DragOn("DIENTU", opts)
    mode = DropMode(opts)
    If drag Then
        AddIntroSlide title, TX(U("\u0110\u1ecdc c\u00e2u v\u00e0 t\u00ecm t\u1eeb th\u00edch h\u1ee3p \u0111i\u1ec1n v\u00e0o ch\u1ed7 tr\u1ed1ng." & vbCr & "K\u00e9o t\u1eeb em ch\u1ecdn th\u1ea3 v\u00e0o c\u00e2u: t\u1eeb \u0111\u00fang s\u1ebd n\u1eb1m v\u00e0o ch\u1ed7 tr\u1ed1ng, t\u1eeb sai b\u1eadt v\u1ec1." & vbCr & "B\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 xem t\u1eeb \u0111\u00fang."), U("Read the sentence and find the word that fills the gap." & vbCr & "Drag your word onto the sentence: the right word fills the gap, a wrong one bounces back." & vbCr & "Click ANSWER to see the right word.")), th
    Else
        AddIntroSlide title, TX(U("\u0110\u1ecdc c\u00e2u v\u00e0 t\u00ecm t\u1eeb th\u00edch h\u1ee3p \u0111i\u1ec1n v\u00e0o ch\u1ed7 tr\u1ed1ng." & vbCr & "B\u1ea5m v\u00e0o t\u1eeb em ch\u1ecdn: t\u1eeb \u0111\u00fang s\u1ebd \u0111\u01b0\u1ee3c \u0111i\u1ec1n v\u00e0o c\u00e2u."), U("Read the sentence and find the word that fills the gap." & vbCr & "Click your word: the right word fills the gap.")), th
    End If
    ow = SW * 0.42: oh = SH * 0.13
    i = 0
    For Each r In rows
        i = i + 1
        sent = CellAt(r, 0)
        word = CellAt(r, 1)
        p = FindBlank(sent, blen)
        If p = 0 Then
            sent = sent & " ___"
            p = FindBlank(sent, blen)
        End If
        shown = Left$(sent, p - 1) & "________" & Mid$(sent, p + blen)
        filled = Left$(sent, p - 1) & word & Mid$(sent, p + blen)

        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("C\u00e2u "), U("Question ")) & i & "/" & n
        fs1 = FitFont(filled, SW * 0.84, SH * 0.32, FS(36), 14)
        If FitFont(shown, SW * 0.84, SH * 0.32, FS(36), 14) < fs1 Then fs1 = FitFont(shown, SW * 0.84, SH * 0.32, FS(36), 14)
        Set card = AddBox(s, SW * 0.06, SH * 0.15, SW * 0.88, SH * 0.32, th.Card, shown, fs1, th.Text, th, True, -1, th.Primary)
        card.Name = "CLG_Sentence"
        Set filledBox = AddBox(s, SW * 0.06, SH * 0.15, SW * 0.88, SH * 0.32, th.Card, filled, fs1, th.Text, th, True, -1, th.Good)
        filledBox.Name = "CLG_Filled"
        If drag Then
            ' Ca the cau la o tha; cau da dien hien khi tha dung
            card.Tags.Add "CLG_ZONE", "1"
            card.Line.DashStyle = msoLineDash
            card.Line.Weight = 2.25
            filledBox.Visible = msoFalse
        End If
        With filledBox.TextFrame.TextRange.Characters(p, Len(word)).Font
            .Color.RGB = BestText(th.Card, th.Card, Darken(th.Good, 0.15))
            .Underline = msoTrue
        End With

        cnt = 0
        words(0) = word
        For k = 2 To 4
            If Len(CellAt(r, k)) > 0 Then cnt = cnt + 1: words(cnt) = CellAt(r, k)
        Next k
        ReDim order(0 To cnt)
        For k = 0 To cnt
            order(k) = k
        Next k
        ShuffleLongs order

        Dim seqOk As Sequence
        For k = 0 To cnt
            x = SW * IIf(k Mod 2 = 0, 0.06, 0.52)
            y = SH * IIf(k <= 1, 0.51, 0.67)
            If cnt = 1 Then y = SH * 0.55
            txt = words(order(k))
            Set opt = AddBox(s, x, y, ow, oh, th.Card, txt, FitFont(txt, ow * 0.9, oh, FS(30), 11), th.Text, th, True, -1, Palette(k))
            opt.Name = "CLG_Word" & (k + 1)
            If drag Then
                MakeDraggable opt, IIf(order(k) = 0, "1", "0"), (order(k) <> 0)
                If order(k) = 0 Then opt.Tags.Add "CLG_OKSHAPE", filledBox.Name
            ElseIf order(k) = 0 Then
                Set ov = AddBox(s, x, y, ow, oh, th.Good, U("\u2714 ") & txt, opt.TextFrame.TextRange.Font.Size, th.OnPrimary, th)
                Set seqOk = NewSeq(s)
                TrigClick seqOk, opt, ov, False, msoAnimEffectZoom
                TrigWith seqOk, card, True
                TrigWith seqOk, filledBox, False
            Else
                Set ov = AddBox(s, x, y, ow, oh, RGB(158, 158, 158), txt, opt.TextFrame.TextRange.Font.Size, RGB(255, 255, 255), th)
                ov.TextFrame2.TextRange.Font.Strike = msoSingleStrike
                Set seq = NewSeq(s)
                TrigClick seq, opt, ov
            End If
            If Not drag Then ov.Name = "CLG_WordResult" & (k + 1)
        Next k
        If drag Then
            Set btn = AddBox(s, SW * 0.04, SH * 0.88, SW * 0.18, SH * 0.09, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
            btn.Name = "CLG_ShowAnswer"
            AddDragControls s, btn, mode, 1, th
            DragSingle s
        End If
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenDienTu = ""
End Function

' ---------------------------------------------------------------------------
'  12. HAI QUA (cay tao hoac bong bay)
' ---------------------------------------------------------------------------
Private Function AddApple(ByVal s As Slide, ByVal cx As Single, ByVal cy As Single, ByVal d As Single, ByVal num As Long, ByVal color As Long, ByRef th As ThemeT) As Shape
    Dim body As Shape, stem As Shape, leaf As Shape, p As String, grp As Shape
    p = "CLG_A" & num & "_"
    Set stem = s.Shapes.AddShape(msoShapeRectangle, cx - d * 0.04, cy - d * 0.62, d * 0.08, d * 0.2)
    stem.Fill.Solid: stem.Fill.ForeColor.RGB = RGB(121, 85, 72): stem.Line.Visible = msoFalse
    stem.Name = p & "Stem"
    Set leaf = s.Shapes.AddShape(msoShapeOval, cx + d * 0.02, cy - d * 0.66, d * 0.3, d * 0.16)
    leaf.Fill.Solid: leaf.Fill.ForeColor.RGB = RGB(67, 160, 71): leaf.Line.Visible = msoFalse
    leaf.Rotation = -25
    leaf.Name = p & "Leaf"
    Set body = s.Shapes.AddShape(msoShapeOval, cx - d / 2, cy - d / 2, d, d)
    Paint body, color
    body.Line.Visible = msoTrue: body.Line.ForeColor.RGB = RGB(255, 255, 255): body.Line.Weight = 2.5
    SoftShadow body
    StyleText body, CStr(num), d * 0.42, RGB(255, 255, 255), th, True
    body.TextFrame.MarginLeft = 0: body.TextFrame.MarginRight = 0
    body.Name = p & "Body"
    Set grp = s.Shapes.Range(Array(stem.Name, leaf.Name, body.Name)).Group
    grp.Name = "CLG_Apple" & num
    Set AddApple = grp
End Function

Private Function AddBalloon(ByVal s As Slide, ByVal cx As Single, ByVal cy As Single, ByVal d As Single, ByVal num As Long, ByVal color As Long, ByRef th As ThemeT) As Shape
    Dim body As Shape, knot As Shape, str1 As Shape, p As String, grp As Shape
    p = "CLG_B" & num & "_"
    Set str1 = s.Shapes.AddLine(cx, cy + d * 0.62, cx + d * 0.08, cy + d * 1.35)
    str1.Line.ForeColor.RGB = RGB(120, 120, 120): str1.Line.Weight = 1.5
    str1.Name = p & "String"
    Set knot = s.Shapes.AddShape(msoShapeIsoscelesTriangle, cx - d * 0.07, cy + d * 0.52, d * 0.14, d * 0.12)
    knot.Fill.Solid: knot.Fill.ForeColor.RGB = Darken(color, 0.15): knot.Line.Visible = msoFalse
    knot.Name = p & "Knot"
    Set body = s.Shapes.AddShape(msoShapeOval, cx - d / 2, cy - d * 0.6, d, d * 1.18)
    Paint body, color
    body.Line.Visible = msoTrue: body.Line.ForeColor.RGB = RGB(255, 255, 255): body.Line.Weight = 2
    SoftShadow body
    StyleText body, CStr(num), d * 0.42, RGB(255, 255, 255), th, True
    body.TextFrame.MarginLeft = 0: body.TextFrame.MarginRight = 0
    body.Name = p & "Body"
    Set grp = s.Shapes.Range(Array(str1.Name, knot.Name, body.Name)).Group
    grp.Name = "CLG_Balloon" & num
    Set AddBalloon = grp
End Function

Public Function GenHaiQua(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, j As Long, n As Long, nr As Long, per As Long, cnt As Long, idx As Long
    Dim board As Slide, s As Slide, endS As Slide, items() As Shape, b As Shape, fin As Shape
    Dim cx As Single, cy As Single, rx As Single, ry As Single, d As Single, y As Single, halfW As Single, x As Single
    Dim balloons As Boolean, crown As Shape, trunk As Shape, ground As Shape, cols As Long

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenHaiQua = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u h\u1ecfi."): Exit Function
    Next r
    n = rows.Count
    balloons = (InStr(1, Norm(CStr(opts(2))), U("b\u00f3ng"), vbTextCompare) > 0 Or InStr(1, Norm(CStr(opts(2))), "bong", vbTextCompare) > 0)
    ReDim items(1 To n)

    Set board = NewGameSlide(th)
    AddTitleBar board, title, th
    If balloons Then
        cols = IIf(n <= 6, n, Int((n + 1) / 2))
        d = SW * 0.8 / (cols + 0.5)
        If d > SH * 0.2 Then d = SH * 0.2
        For i = 1 To n
            If n <= 6 Then
                j = i - 1: y = SH * 0.42
            Else
                j = (i - 1) Mod cols: y = SH * IIf(i <= cols, 0.32, 0.56)
            End If
            x = SW * 0.5 - (cols - 1) * (SW * 0.84 / cols) / 2 + j * (SW * 0.84 / cols)
            If n > 6 And i > cols Then x = x + SW * 0.84 / cols / 2
            If x > SW * 0.92 Then x = SW * 0.92
            Set items(i) = AddBalloon(board, x, y, d, i, Palette(i - 1), th)
        Next i
    Else
        ' Cay: tan la va than cay
        cx = SW * 0.46: cy = SH * 0.44: rx = SW * 0.33: ry = SH * 0.27
        Set ground = board.Shapes.AddShape(msoShapeRectangle, 0, SH * 0.9, SW, SH * 0.1)
        ground.Fill.Solid: ground.Fill.ForeColor.RGB = RGB(139, 195, 74): ground.Line.Visible = msoFalse
        ground.Name = "CLG_Ground"
        Set trunk = board.Shapes.AddShape(msoShapeRectangle, cx - SW * 0.035, cy + ry * 0.6, SW * 0.07, SH * 0.9 - (cy + ry * 0.6))
        trunk.Fill.Solid: trunk.Fill.ForeColor.RGB = RGB(121, 85, 72): trunk.Line.Visible = msoFalse
        trunk.Name = "CLG_Trunk"
        Set crown = board.Shapes.AddShape(msoShapeCloud, cx - rx * 1.08, cy - ry * 1.08, rx * 2.16, ry * 2.16)
        crown.Fill.Solid: crown.Fill.ForeColor.RGB = RGB(56, 142, 60)
        crown.Line.Visible = msoTrue: crown.Line.ForeColor.RGB = RGB(46, 125, 50): crown.Line.Weight = 3
        SoftShadow crown, 0.4
        crown.Name = "CLG_Crown"
        nr = IIf(n <= 3, 1, IIf(n <= 7, 2, 3))
        d = SH * IIf(n <= 7, 0.13, 0.11)
        idx = 0
        For j = 0 To nr - 1
            per = n \ nr
            If j < n Mod nr Then per = per + 1
            If nr = 1 Then y = cy Else y = cy - ry * 0.5 + j * (ry * 1.0 / (nr - 1))
            halfW = rx * Sqr(1 - ((y - cy) / ry) ^ 2) * 0.78
            For cnt = 0 To per - 1
                idx = idx + 1
                If per = 1 Then x = cx Else x = cx - halfW + cnt * (2 * halfW / (per - 1))
                Set items(idx) = AddApple(board, x, y, d, idx, IIf(idx Mod 3 = 0, RGB(245, 124, 0), RGB(211, 47, 47)), th)
            Next cnt
        Next j
    End If
    Set fin = AddBox(board, SW * 0.82, SH * 0.88, SW * 0.16, SH * 0.09, th.Accent, TX(U("K\u1ebft th\u00fac  \u25ba"), U("Finish \u25ba")), FS(18), th.OnPrimary, th)
    fin.Name = "CLG_Finish"
    AddTileCounter board, n, th

    i = 0
    For Each r In rows
        i = i + 1
        Set s = AddQuestionSlide(IIf(balloons, TX(U("B\u00f3ng bay s\u1ed1 "), U("Balloon ")), TX(U("Qu\u1ea3 s\u1ed1 "), U("Fruit "))) & i, CellAt(r, 0), CellAt(r, 1), Palette(i - 1), board, IIf(balloons, TX(U("\u25c4  V\u1ec1 ch\u00f9m b\u00f3ng"), U("\u25c4 Back to balloons")), TX(U("\u25c4  V\u1ec1 c\u00e2y"), U("\u25c4 Back to tree"))), th)
        LinkTile board, items(i), i, s
    Next r
    AddEndSlide title, th
    Set endS = LastAddedSlide()
    LinkToSlide fin, endS
    GenHaiQua = ""
End Function

' ---------------------------------------------------------------------------
'  13. XEP CHU
' ---------------------------------------------------------------------------
' So chu cai (khong tinh khoang trang) cua mot tu
Private Function CountLetters(ByVal gl As Collection) As Long
    Dim g As Variant, c As Long
    For Each g In gl
        If Not IsBlankGlyph(CStr(g)) Then c = c + 1
    Next g
    CountLetters = c
End Function

Public Function GenXepChu(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, k As Long, n As Long, L As Long, nG As Long, tries As Long, same As Boolean
    Dim gl As Collection, word As String, hint As String, letters() As String, order() As Long
    Dim s As Slide, tile As Shape, slot As Shape, ov As Shape, btn As Shape, seq As Sequence, first As Boolean
    Dim ts As Single, gap As Single, totalW As Single, x As Single, units As Single
    Dim drag As Boolean, mode As String
    drag = DragOn("XEPCHU", opts)
    If drag Then mode = DropMode(opts)

    i = 0
    For Each r In rows
        i = i + 1
        word = CellAt(r, 0)
        If Len(word) = 0 Then GenXepChu = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 t\u1eeb."): Exit Function
        L = CountLetters(Glyphs(UCase$(word)))
        If L < 2 Or L > 16 Then GenXepChu = U("D\u00f2ng ") & i & U(": t\u1eeb c\u1ea7n c\u00f3 t\u1eeb 2 \u0111\u1ebfn 16 ch\u1eef c\u00e1i."): Exit Function
    Next r

    n = rows.Count
    If drag Then
        AddIntroSlide title, TX(U("C\u00e1c ch\u1eef c\u00e1i \u0111\u00e3 b\u1ecb x\u00e1o tr\u1ed9n." & vbCr & "K\u00e9o t\u1eebng ch\u1eef c\u00e1i th\u1ea3 v\u00e0o \u00f4 b\u00ean d\u01b0\u1edbi \u0111\u1ec3 \u0111\u01b0\u1ee3c t\u1eeb \u0111\u00fang." & vbCr & "\u0110\u00fang th\u00ec ch\u1eef n\u1eb1m g\u1ecdn trong \u00f4; b\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 x\u1ebfp t\u1ea5t c\u1ea3."), U("The letters are mixed up." & vbCr & "Drag each letter into the boxes below to make the word." & vbCr & "A correct letter stays in its box; click ANSWER to place them all.")), th
    Else
        AddIntroSlide title, TX(U("C\u00e1c ch\u1eef c\u00e1i \u0111\u00e3 b\u1ecb x\u00e1o tr\u1ed9n." & vbCr & "H\u00e3y s\u1eafp x\u1ebfp l\u1ea1i \u0111\u1ec3 \u0111\u01b0\u1ee3c t\u1eeb \u0111\u00fang." & vbCr & "B\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 ki\u1ec3m tra."), U("The letters are mixed up." & vbCr & "Put them in order to make the word." & vbCr & "Click ANSWER to check.")), th
    End If
    i = 0
    For Each r In rows
        i = i + 1
        word = UCase$(CellAt(r, 0))
        hint = CellAt(r, 1)
        Set gl = Glyphs(word)
        nG = gl.Count
        L = CountLetters(gl)
        ReDim letters(0 To L - 1)
        k = 0
        Dim gv As Variant
        For Each gv In gl
            If Not IsBlankGlyph(CStr(gv)) Then letters(k) = CStr(gv): k = k + 1
        Next gv
        ReDim order(0 To L - 1)
        For k = 0 To L - 1
            order(k) = k
        Next k
        ' Xao tron, tranh trung voi thu tu dung
        For tries = 1 To 12
            ShuffleLongs order
            same = True
            For k = 0 To L - 1
                If letters(order(k)) <> letters(k) Then same = False: Exit For
            Next k
            If Not same Then Exit For
        Next tries

        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("T\u1eeb "), U("Word ")) & i & "/" & n
        If Len(hint) = 0 Then hint = TX(U("S\u1eafp x\u1ebfp c\u00e1c ch\u1eef c\u00e1i th\u00e0nh t\u1eeb c\u00f3 ngh\u0129a"), U("Unscramble the letters to make a word"))
        AddBox s, SW * 0.08, SH * 0.15, SW * 0.84, SH * 0.17, th.Card, hint, FitFont(hint, SW * 0.8, SH * 0.17, FS(28), 12), th.Text, th, True, -1, th.Primary

        ' Co o dap an (giu khoang trang giua cac tu)
        gap = SW * 0.01
        units = 0
        For Each gv In gl
            If IsBlankGlyph(CStr(gv)) Then units = units + 0.5 Else units = units + 1
        Next gv
        Dim slotTs As Single
        slotTs = (SW * 0.9 - gap * (nG - 1)) / units
        If slotTs > SH * 0.14 Then slotTs = SH * 0.14

        ' Hang chu cai xao tron (keo tha: cung co voi o de chu nam gon trong o)
        ts = (SW * 0.9 - gap * (L - 1)) / L
        If ts > SH * 0.14 Then ts = SH * 0.14
        If drag Then ts = slotTs
        totalW = L * ts + (L - 1) * gap
        For k = 0 To L - 1
            Set tile = AddBox(s, (SW - totalW) / 2 + k * (ts + gap), SH * 0.37, ts, ts, Palette(k), letters(order(k)), ts * 0.5, RGB(255, 255, 255), th)
            tile.TextFrame.MarginLeft = 0: tile.TextFrame.MarginRight = 0
            tile.Name = "CLG_Tile" & (k + 1)
            If drag Then
                tile.Shadow.Visible = msoFalse
                With tile
                    .Tags.Add "CLG_DRAG", "1"
                    .Tags.Add "CLG_ANS", letters(order(k))
                    .Tags.Add "CLG_X0", CStr(CLng(.Left * 100))
                    .Tags.Add "CLG_Y0", CStr(CLng(.Top * 100))
                End With
                LinkMacro tile, "CLG_KeoTha"
            End If
        Next k

        ts = slotTs
        totalW = units * ts + (nG - 1) * gap
        x = (SW - totalW) / 2
        If Not drag Then Set seq = NewSeq(s)
        Set btn = AddBox(s, SW * 0.04, SH * IIf(drag, 0.88, 0.86), SW * IIf(drag, 0.18, 0.22), SH * IIf(drag, 0.09, 0.1), th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
        btn.Name = "CLG_ShowAnswer"
        first = True
        k = 0
        For Each gv In gl
            If IsBlankGlyph(CStr(gv)) Then
                x = x + ts * 0.5 + gap
            Else
                k = k + 1
                Set slot = AddBox(s, x, SH * 0.6, ts, ts, th.Card, "", FS(10), th.Text, th, True, -1, th.Primary)
                slot.Name = "CLG_Slot" & k
                If drag Then
                    ' O tha: nhan dung chu cai nay, moi o chi chua mot chu
                    slot.Line.DashStyle = msoLineDash
                    slot.Tags.Add "CLG_ZONE", CStr(gv)
                    slot.Tags.Add "CLG_ONE", "1"
                Else
                    Set ov = AddBox(s, x, SH * 0.6, ts, ts, th.Good, CStr(gv), ts * 0.5, th.OnPrimary, th)
                    ov.TextFrame.MarginLeft = 0: ov.TextFrame.MarginRight = 0
                    ov.Name = "CLG_Letter" & k
                    If first Then
                        TrigClick seq, btn, ov, False, msoAnimEffectZoom
                        first = False
                    Else
                        TrigAfter seq, ov, 0.05
                    End If
                End If
                x = x + ts + gap
            End If
        Next gv
        If drag Then
            ' Chu cai phai nam tren cac o (o ve sau nen dang che mat chu khi tha vao)
            For k = 1 To L
                s.Shapes("CLG_Tile" & k).ZOrder msoBringToFront
            Next k
            AddDragControls s, btn, mode, L, th
        End If
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenXepChu = ""
End Function

' ---------------------------------------------------------------------------
'  14. DOAN CHU CAI
' ---------------------------------------------------------------------------
Public Function GenDoanChu(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, k As Long, j As Long, n As Long, L As Long, nG As Long, cntMatch As Long
    Dim gl As Collection, gv As Variant, word As String, hint As String, keys As Variant, key As String
    Dim gArr() As String, letterShp() As Shape, isLetter() As Boolean
    Dim s As Slide, slot As Shape, ov As Shape, kb As Shape, mark As Shape, btn As Shape, seq As Sequence
    Dim ss As Single, gap As Single, totalW As Single, x As Single, units As Single, kw As Single, kh As Single, kx0 As Single

    i = 0
    For Each r In rows
        i = i + 1
        word = CellAt(r, 0)
        If Len(word) = 0 Then GenDoanChu = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 t\u1eeb."): Exit Function
        L = CountLetters(Glyphs(UCase$(word)))
        If L < 2 Or L > 16 Then GenDoanChu = U("D\u00f2ng ") & i & U(": t\u1eeb c\u1ea7n c\u00f3 t\u1eeb 2 \u0111\u1ebfn 16 ch\u1eef c\u00e1i."): Exit Function
    Next r

    keys = Array("A", "B", "C", "D", U("\u0110"), "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z")
    n = rows.Count
    AddIntroSlide title, TX(U("\u0110o\u00e1n xem t\u1eeb b\u00ed \u1ea9n c\u00f3 nh\u1eefng ch\u1eef c\u00e1i n\u00e0o." & vbCr & "B\u1ea5m v\u00e0o ch\u1eef c\u00e1i tr\u00ean b\u00e0n ph\u00edm: n\u1ebfu c\u00f3, c\u00e1c \u00f4 ch\u1ee9a ch\u1eef \u0111\u00f3 s\u1ebd m\u1edf ra (kh\u00f4ng ph\u00e2n bi\u1ec7t d\u1ea5u)." & vbCr & "\u0110o\u00e1n \u0111\u01b0\u1ee3c c\u1ea3 t\u1eeb th\u00ec b\u1ea5m M\u1ede H\u1ebeT."), U("Guess which letters are in the mystery word." & vbCr & "Click a letter on the keyboard: if it is in the word, those boxes open." & vbCr & "Know the whole word? Click SHOW ALL.")), th
    i = 0
    For Each r In rows
        i = i + 1
        word = UCase$(CellAt(r, 0))
        hint = CellAt(r, 1)
        Set gl = Glyphs(word)
        nG = gl.Count
        ReDim gArr(1 To nG): ReDim letterShp(1 To nG): ReDim isLetter(1 To nG)

        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("T\u1eeb "), U("Word ")) & i & "/" & n
        If Len(hint) = 0 Then hint = TX(U("T\u1eeb n\u00e0y c\u00f3 "), U("This word has ")) & CountLetters(gl) & TX(U(" ch\u1eef c\u00e1i"), U(" letters"))
        AddBox s, SW * 0.06, SH * 0.14, SW * 0.88, SH * 0.14, th.Card, hint, FitFont(hint, SW * 0.84, SH * 0.14, FS(26), 11), th.Text, th, True, -1, th.Primary

        ' O chu
        gap = SW * 0.008
        units = 0
        For Each gv In gl
            If IsBlankGlyph(CStr(gv)) Then units = units + 0.5 Else units = units + 1
        Next gv
        ss = (SW * 0.9 - gap * (nG - 1)) / units
        If ss > SH * 0.13 Then ss = SH * 0.13
        totalW = units * ss + (nG - 1) * gap
        x = (SW - totalW) / 2
        k = 0
        For Each gv In gl
            k = k + 1
            gArr(k) = CStr(gv)
            If IsBlankGlyph(gArr(k)) Then
                x = x + ss * 0.5 + gap
            Else
                isLetter(k) = (Len(BaseLetter(gArr(k))) > 0)
                Set slot = AddBox(s, x, SH * 0.32, ss, ss, th.Card, IIf(isLetter(k), "", gArr(k)), ss * 0.5, th.Text, th, True, -1, th.Primary)
                slot.Name = "CLG_Slot" & k
                If isLetter(k) Then
                    Set ov = AddBox(s, x, SH * 0.32, ss, ss, th.Good, gArr(k), ss * 0.5, th.OnPrimary, th)
                    ov.TextFrame.MarginLeft = 0: ov.TextFrame.MarginRight = 0
                    ov.Name = "CLG_Letter" & k
                    Set letterShp(k) = ov
                End If
                x = x + ss + gap
            End If
        Next gv

        ' Ban phim 27 phim, 3 hang x 9
        kw = SW * 0.085: kh = SH * 0.095
        kx0 = (SW - (9 * kw + 8 * SW * 0.008)) / 2
        For j = 0 To UBound(keys)
            key = CStr(keys(j))
            x = kx0 + (j Mod 9) * (kw + SW * 0.008)
            Set kb = AddBox(s, x, SH * 0.5 + (j \ 9) * (kh + SH * 0.012), kw, kh, th.Primary, key, FS(24), th.OnPrimary, th)
            kb.Name = "CLG_Key" & (j + 1)
            Set seq = NewSeq(s)
            cntMatch = 0
            For k = 1 To nG
                If isLetter(k) Then
                    If BaseLetter(gArr(k)) = key Then
                        If cntMatch = 0 Then
                            TrigClick seq, kb, letterShp(k), False, msoAnimEffectZoom
                        Else
                            TrigWith seq, letterShp(k), False, msoAnimEffectZoom
                        End If
                        cntMatch = cntMatch + 1
                    End If
                End If
            Next k
            If cntMatch > 0 Then
                Set mark = AddBox(s, kb.Left, kb.Top, kw, kh, th.Good, key, FS(24), th.OnPrimary, th)
                TrigWith seq, mark
            Else
                Set mark = AddBox(s, kb.Left, kb.Top, kw, kh, RGB(158, 158, 158), key, FS(24), RGB(255, 255, 255), th)
                mark.TextFrame2.TextRange.Font.Strike = msoSingleStrike
                TrigClick seq, kb, mark
            End If
            mark.Name = "CLG_KeyDone" & (j + 1)
        Next j

        Set btn = AddBox(s, SW * 0.06, SH * 0.88, SW * 0.2, SH * 0.09, th.Bad, TX(U("M\u1ede H\u1ebeT"), U("SHOW ALL")), FS(20), th.OnPrimary, th)
        btn.Name = "CLG_RevealAll"
        Set seq = NewSeq(s)
        cntMatch = 0
        For k = 1 To nG
            If isLetter(k) Then
                If cntMatch = 0 Then
                    TrigClick seq, btn, letterShp(k), False, msoAnimEffectZoom
                Else
                    TrigWith seq, letterShp(k), False, msoAnimEffectZoom
                End If
                cntMatch = cntMatch + 1
            End If
        Next k
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenDoanChu = ""
End Function

' ---------------------------------------------------------------------------
'  15. THE GHI NHO (lat qua lat lai)
' ---------------------------------------------------------------------------
Private Function AddCardFront(ByVal s As Slide, ByVal txt As String, ByVal color As Long, ByRef th As ThemeT) As Shape
    Dim f As Shape
    Set f = AddBox(s, SW * 0.14, SH * 0.17, SW * 0.72, SH * 0.62, color, txt, FitFont(txt, SW * 0.66, SH * 0.58, FS(54), 16), RGB(255, 255, 255), th)
    f.Line.Visible = msoTrue: f.Line.ForeColor.RGB = RGB(255, 255, 255): f.Line.Weight = 6
    Set AddCardFront = f
End Function

Private Sub StretchFx(ByVal eff As Effect)
    On Error Resume Next
    eff.EffectParameters.Direction = msoAnimDirectionAcross
End Sub

Public Function GenTheGhiNho(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, fTxt As String, bTxt As String
    Dim s As Slide, front As Shape, front2 As Shape, back As Shape, seq As Sequence, lbl As Shape

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenTheGhiNho = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 m\u1eb7t tr\u01b0\u1edbc."): Exit Function
        If Len(CellAt(r, 1)) = 0 Then GenTheGhiNho = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 m\u1eb7t sau."): Exit Function
    Next r

    n = rows.Count
    i = 0
    For Each r In rows
        i = i + 1
        fTxt = CellAt(r, 0): bTxt = CellAt(r, 1)
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("Th\u1ebb "), U("Card ")) & i & "/" & n
        ' Thu tu chong: mat sau (duoi), mat truoc thu hai, mat truoc (tren cung)
        Set back = AddBox(s, SW * 0.14, SH * 0.17, SW * 0.72, SH * 0.62, th.Card, bTxt, FitFont(bTxt, SW * 0.66, SH * 0.58, FS(44), 14), th.Text, th, True, -1, Palette(i - 1))
        back.Line.Weight = 6
        back.Name = "CLG_CardBack"
        Set front2 = AddCardFront(s, fTxt, Palette(i - 1), th)
        front2.Name = "CLG_CardFront2"
        Set front = AddCardFront(s, fTxt, Palette(i - 1), th)
        front.Name = "CLG_CardFront"
        Set lbl = AddLabel(s, SW * 0.14, SH * 0.8, SW * 0.72, SH * 0.06, TX(U("B\u1ea5m v\u00e0o th\u1ebb \u0111\u1ec3 l\u1eadt"), U("Click the card to flip it")), FS(16), th.Text, th, False)
        lbl.Name = "CLG_FlipHint"

        ' Bam mat truoc: mat truoc thu hep lai, mat sau mo ra
        Set seq = NewSeq(s)
        StretchFx AddFx(seq, front, msoAnimEffectStretch, msoAnimTriggerOnShapeClick, True, 0.25, front)
        StretchFx AddFx(seq, back, msoAnimEffectStretch, msoAnimTriggerAfterPrevious, False, 0.25)
        ' Bam mat sau: mat truoc (ban thu hai) hien lai de che mat sau
        Set seq = NewSeq(s)
        StretchFx AddFx(seq, front2, msoAnimEffectStretch, msoAnimTriggerOnShapeClick, False, 0.3, back)
        ' Bam mat truoc thu hai: an di, lai thay mat sau
        Set seq = NewSeq(s)
        StretchFx AddFx(seq, front2, msoAnimEffectStretch, msoAnimTriggerOnShapeClick, True, 0.3, front2)

        If i > 1 Then AddPrevButton s, th
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenTheGhiNho = ""
End Function
