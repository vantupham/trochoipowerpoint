Attribute VB_Name = "modGamesE"
' ===========================================================================
'  Tro choi lop hoc - Giai doan 3, dot 1: Do vui, tu duy
'   21. Do hinh            22. Hai that mot gia     23. Leo thang cau hoi
'   24. Me cung kien thuc  25. Truy tim kho bau     26. Giai mat thu
'  Tat ca chi dung trigger va lien ket (khong can macro).
' ===========================================================================
Option Explicit

' A/B/C/D -> 1..4 (0 neu khong hop le)
Private Function KeyIdx4(ByVal s As String) As Long
    s = UCase$(Trim$(s))
    If Len(s) = 0 Then Exit Function
    KeyIdx4 = InStr("ABCD", Left$(s, 1))
End Function

' Kiem tra mot dong cau hoi 4 lua chon: cot 0 cau hoi, 1..4 lua chon, cot keyCol dap an
Private Function CheckChoiceRow(ByVal r As Variant, ByVal i As Long, ByVal keyCol As Long, ByVal what As String) As String
    Dim k As Long, cnt As Long, key As Long
    If Len(CellAt(r, 0)) = 0 Then CheckChoiceRow = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 ") & what & ".": Exit Function
    For k = 1 To 4
        If Len(CellAt(r, k)) > 0 Then cnt = cnt + 1
    Next k
    If cnt < 2 Then CheckChoiceRow = U("D\u00f2ng ") & i & U(": c\u1ea7n \u00edt nh\u1ea5t 2 l\u1ef1a ch\u1ecdn."): Exit Function
    key = KeyIdx4(CellAt(r, keyCol))
    If key = 0 Then CheckChoiceRow = U("D\u00f2ng ") & i & U(": c\u1ed9t \u0110\u00e1p \u00e1n \u0111\u00fang ph\u1ea3i l\u00e0 A, B, C ho\u1eb7c D."): Exit Function
    If Len(CellAt(r, key)) = 0 Then CheckChoiceRow = U("D\u00f2ng ") & i & U(": \u0111\u00e1p \u00e1n \u0111\u00fang l\u00e0 ") & Mid$("ABCD", key, 1) & U(" nh\u01b0ng \u00f4 l\u1ef1a ch\u1ecdn \u0111\u00f3 \u0111ang tr\u1ed1ng.")
End Function

' Cac lua chon xep doc trong khung (x, y, w, h). Bam lua chon dung -> hien khung xanh,
' lua chon sai -> gach xam. Tra ve mang cac hinh lua chon (1..4, Nothing neu trong)
Private Sub AddChoices(ByVal s As Slide, ByVal r As Variant, ByVal key As Long, ByVal x As Single, ByVal y As Single, _
                       ByVal w As Single, ByVal h As Single, ByRef th As ThemeT, ByRef opts() As Shape)
    Dim k As Long, cnt As Long, gap As Single, oh As Single, txt As String, opt As Shape, ov As Shape, seq As Sequence, yy As Single
    ReDim opts(1 To 4)
    For k = 1 To 4
        If Len(CellAt(r, k)) > 0 Then cnt = cnt + 1
    Next k
    gap = SH * 0.02
    oh = (h - gap * (cnt - 1)) / cnt
    If oh > SH * 0.16 Then oh = SH * 0.16
    yy = y
    For k = 1 To 4
        If Len(CellAt(r, k)) > 0 Then
            txt = Mid$("ABCD", k, 1) & ". " & CellAt(r, k)
            Set opt = AddBox(s, x, yy, w, oh, th.Card, txt, FitFont(txt, w * 0.92, oh, FS(26), 11), th.Text, th, True, -1, Palette(k - 1))
            opt.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignLeft
            opt.TextFrame.MarginLeft = SW * 0.015
            opt.Name = "CLG_Opt" & k
            If k = key Then
                Set ov = AddBox(s, x, yy, w, oh, th.Good, txt, opt.TextFrame.TextRange.Font.Size, th.OnPrimary, th)
            Else
                Set ov = AddBox(s, x, yy, w, oh, RGB(158, 158, 158), txt, opt.TextFrame.TextRange.Font.Size, RGB(255, 255, 255), th)
                ov.TextFrame2.TextRange.Font.Strike = msoSingleStrike
            End If
            ov.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignLeft
            ov.TextFrame.MarginLeft = SW * 0.015
            ov.Name = "CLG_Result" & k
            Set seq = NewSeq(s)
            TrigClick seq, opt, ov, False, IIf(k = key, msoAnimEffectZoom, msoAnimEffectFade)
            Set opts(k) = opt
            yy = yy + oh + gap
        End If
    Next k
End Sub

' ---------------------------------------------------------------------------
'  21. DO HINH: nhin anh (hoac doc cau do), chon dap an
' ---------------------------------------------------------------------------
Public Function GenDoHinh(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, e As String, s As Slide, q As String, opts() As Shape

    i = 0
    For Each r In rows
        i = i + 1
        e = CheckChoiceRow(r, i, 5, U("h\u00ecnh ho\u1eb7c c\u00e2u \u0111\u1ed1"))
        If Len(e) > 0 Then GenDoHinh = e: Exit Function
    Next r
    n = rows.Count
    AddIntroSlide title, TX(U("Quan s\u00e1t h\u00ecnh th\u1eadt k\u1ef9 r\u1ed3i ch\u1ecdn \u0111\u00e1p \u00e1n \u0111\u00fang." & vbCr & "B\u1ea5m v\u00e0o m\u1ed9t l\u1ef1a ch\u1ecdn \u0111\u1ec3 ki\u1ec3m tra."), U("Look at the picture carefully and choose the right answer." & vbCr & "Click an option to check.")), th
    i = 0
    For Each r In rows
        i = i + 1
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("C\u00e2u "), U("Question ")) & i & "/" & n
        q = CellAt(r, 0)
        AddBox s, SW * 0.04, SH * 0.15, SW * 0.5, SH * 0.7, th.Card, q, FitFont(q, SW * 0.46, SH * 0.66, FS(40), 14), th.Text, th, True, -1, th.Primary
        AddChoices s, r, KeyIdx4(CellAt(r, 5)), SW * 0.57, SH * 0.15, SW * 0.39, SH * 0.7, th, opts
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenDoHinh = ""
End Function

' ---------------------------------------------------------------------------
'  22. HAI THAT MOT GIA: ba nhan dinh, tim cau gia
' ---------------------------------------------------------------------------
Public Function GenHaiThat(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, k As Long, fake As Long, s As Slide, txt As String, expl As String
    Dim card As Shape, ov As Shape, ex As Shape, seq As Sequence, y As Single, ch As Single, gap As Single

    i = 0
    For Each r In rows
        i = i + 1
        For k = 0 To 2
            If Len(CellAt(r, k)) = 0 Then GenHaiThat = U("D\u00f2ng ") & i & U(": c\u1ea7n \u0111\u1ee7 3 nh\u1eadn \u0111\u1ecbnh."): Exit Function
        Next k
        fake = CLng(Val(CellAt(r, 3)))
        If fake < 1 Or fake > 3 Then GenHaiThat = U("D\u00f2ng ") & i & U(": c\u1ed9t C\u00e2u gi\u1ea3 ph\u1ea3i l\u00e0 1, 2 ho\u1eb7c 3."): Exit Function
    Next r
    n = rows.Count
    AddIntroSlide title, TX(U("M\u1ed7i l\u01b0\u1ee3t c\u00f3 3 nh\u1eadn \u0111\u1ecbnh: 2 c\u00e2u th\u1eadt, 1 c\u00e2u gi\u1ea3." & vbCr & "Th\u1ea3o lu\u1eadn, ch\u1ecdn c\u00e2u GI\u1ea2 v\u00e0 gi\u1ea3i th\u00edch v\u00ec sao." & vbCr & "B\u1ea5m v\u00e0o t\u1eebng nh\u1eadn \u0111\u1ecbnh \u0111\u1ec3 ki\u1ec3m tra."), U("Each round has 3 statements: 2 truths and 1 lie." & vbCr & "Discuss, find the LIE and explain why." & vbCr & "Click each statement to check.")), th
    gap = SH * 0.025
    ch = SH * 0.165
    i = 0
    For Each r In rows
        i = i + 1
        fake = CLng(Val(CellAt(r, 3)))
        expl = CellAt(r, 4)
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("L\u01b0\u1ee3t "), U("Turn ")) & i & "/" & n
        Set ex = Nothing
        If Len(expl) > 0 Then
            Set ex = AddBox(s, SW * 0.06, SH * 0.735, SW * 0.74, SH * 0.12, th.Card, expl, FitFont(expl, SW * 0.7, SH * 0.12, FS(20), 10), th.Text, th, False, -1, th.Bad)
            ex.Name = "CLG_Explain"
        End If
        For k = 0 To 2
            y = SH * 0.15 + k * (ch + gap)
            txt = (k + 1) & ". " & CellAt(r, k)
            Set card = AddBox(s, SW * 0.06, y, SW * 0.88, ch, th.Card, txt, FitFont(txt, SW * 0.84, ch, FS(26), 11), th.Text, th, True, -1, Palette(k))
            card.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignLeft
            card.TextFrame.MarginLeft = SW * 0.02
            card.Name = "CLG_Stmt" & (k + 1)
            If k + 1 = fake Then
                txt = TX(U("GI\u1ea2  \u2718  "), U("FALSE \u2718 ")) & CellAt(r, k)
                Set ov = AddBox(s, SW * 0.06, y, SW * 0.88, ch, th.Bad, txt, card.TextFrame.TextRange.Font.Size, th.OnPrimary, th)
            Else
                txt = TX(U("TH\u1eacT  \u2714  "), U("TRUE \u2714 ")) & CellAt(r, k)
                Set ov = AddBox(s, SW * 0.06, y, SW * 0.88, ch, th.Good, txt, card.TextFrame.TextRange.Font.Size, th.OnPrimary, th)
            End If
            ov.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignLeft
            ov.TextFrame.MarginLeft = SW * 0.02
            ov.Name = "CLG_Reveal" & (k + 1)
            Set seq = NewSeq(s)
            TrigClick seq, card, ov, False, IIf(k + 1 = fake, msoAnimEffectZoom, msoAnimEffectFade)
            If k + 1 = fake And Not ex Is Nothing Then TrigWith seq, ex
        Next k
        If Not ex Is Nothing Then ex.ZOrder msoBringToFront
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenHaiThat = ""
End Function

' ---------------------------------------------------------------------------
'  23. LEO THANG CAU HOI: cau kho dan, thang diem ben phai, tro giup 50:50
' ---------------------------------------------------------------------------
Public Function GenLeoThang(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, e As String, s As Slide, q As String, k As Long, j As Long
    Dim pts() As String, help As Boolean, choiceShp() As Shape, wrong() As Long, nw As Long, b As Shape, seq As Sequence
    Dim lx As Single, lw As Single, ly As Single, lh As Single, rh As Single, st As Shape, col As Long, txtCol As Long

    i = 0
    For Each r In rows
        i = i + 1
        e = CheckChoiceRow(r, i, 5, U("c\u00e2u h\u1ecfi"))
        If Len(e) > 0 Then GenLeoThang = e: Exit Function
    Next r
    n = rows.Count
    help = (InStr(1, Plain(CStr(opts(2))), "co") = 1)
    ReDim pts(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        pts(i) = CellAt(r, 6)
        If Len(pts(i)) = 0 Then pts(i) = CStr(i * 10)
    Next r

    AddIntroSlide title, U("Tr\u1ea3 l\u1eddi l\u1ea7n l\u01b0\u1ee3t c\u00e1c c\u00e2u h\u1ecfi, c\u00e2u sau kh\u00f3 h\u01a1n c\u00e2u tr\u01b0\u1edbc." & vbCr & "M\u1ed7i c\u00e2u \u0111\u00fang leo l\u00ean m\u1ed9t b\u1eadc. B\u1eadc c\u00f3 ng\u00f4i sao l\u00e0 m\u1ed1c an to\u00e0n." & IIf(help, vbCr & "M\u1ed7i c\u00e2u c\u00f3 m\u1ed9t quy\u1ec1n tr\u1ee3 gi\u00fap 50:50 (b\u1ecf b\u1edbt hai l\u1ef1a ch\u1ecdn sai).", "")), th
    lx = SW * 0.79: lw = SW * 0.18: ly = SH * 0.14: lh = SH * 0.72
    ' Ban 1.9: co nhan vat thi thang hep lai, ban nho dung canh bac dang choi
    If gCharOn Then lx = SW * 0.815: lw = SW * 0.155
    rh = lh / n
    i = 0
    For Each r In rows
        i = i + 1
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("B\u1eadc "), U("Level ")) & i & "/" & n
        ' Thang diem: bac cao nhat o tren
        For j = 1 To n
            If j = i Then
                col = th.Accent: txtCol = th.OnPrimary
            ElseIf j < i Then
                col = th.Good: txtCol = th.OnPrimary
            Else
                col = th.Card: txtCol = th.Text
            End If
            Set st = AddBox(s, lx, ly + (n - j) * rh + rh * 0.08, lw, rh * 0.84, col, IIf(j Mod 5 = 0, U("\u2605 "), "") & j & U(" \u00b7 ") & pts(j), FitFont(U("00 \u00b7 ") & pts(j), lw, rh * 0.84, FS(16), 7), txtCol, th, (j = i Or j Mod 5 = 0), -1, IIf(col = th.Card, Mix(th.Card, th.Primary, 0.4), -1))
            st.Shadow.Visible = msoFalse
            st.Name = "CLG_Step" & j
        Next j
        If gCharOn Then
            Dim fy As Single, kh As Single
            fy = ly + (n - i) * rh + rh * 0.92
            kh = SH * 0.14
            If fy - kh < SH * 0.13 Then kh = fy - SH * 0.13
            DrawKid s, SW * 0.792, fy, kh, TeamColor(1), "RUN", i, 1, "CLG_Climber"
        End If
        q = CellAt(r, 0)
        AddBox s, SW * 0.03, SH * 0.14, SW * 0.73, SH * 0.27, th.Card, q, FitFont(q, SW * 0.69, SH * 0.27, FS(32), 12), th.Text, th, True, -1, th.Primary
        AddChoices s, r, KeyIdx4(CellAt(r, 5)), SW * 0.03, SH * 0.44, SW * 0.73, SH * 0.41, th, choiceShp
        ' 50:50: an hai lua chon sai chon ngau nhien
        If help Then
            ReDim wrong(0 To 3)
            nw = 0
            For k = 1 To 4
                If Not choiceShp(k) Is Nothing And k <> KeyIdx4(CellAt(r, 5)) Then wrong(nw) = k: nw = nw + 1
            Next k
            If nw >= 2 Then
                ReDim Preserve wrong(0 To nw - 1)
                ShuffleLongs wrong
                Set b = AddBox(s, SW * 0.03, SH * 0.88, SW * 0.14, SH * 0.09, th.Primary, "50:50", FS(20), th.OnPrimary, th, True, msoShapeOval)
                b.Name = "CLG_Help5050"
                Set seq = NewSeq(s)
                TrigClick seq, b, choiceShp(wrong(0)), True
                TrigWith seq, choiceShp(wrong(1)), True
                TrigWith seq, b, True
            End If
        End If
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenLeoThang = ""
End Function

' ---------------------------------------------------------------------------
'  24. ME CUNG KIEN THUC: moi nga re mot cau hoi, chon dung cua moi di tiep
' ---------------------------------------------------------------------------
Private Function AddDoor(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                         ByVal color As Long, ByVal letter As String, ByVal txt As String, ByRef th As ThemeT) As Shape
    Dim d As Shape, knob As Shape, t As String
    t = TX(U("C\u1eeda "), U("Door ")) & letter & vbCr & txt
    Set d = AddBox(s, x, y, w, h, color, t, FitFont(t, w * 0.85, h * 0.8, FS(24), 10), RGB(255, 255, 255), th, True, msoShapeRound2SameRectangle)
    On Error Resume Next
    d.Adjustments(1) = 0.5
    On Error GoTo 0
    d.Line.Visible = msoTrue: d.Line.ForeColor.RGB = Darken(color, 0.35): d.Line.Weight = 4
    Set knob = s.Shapes.AddShape(msoShapeOval, x + w * 0.8, y + h * 0.55, w * 0.07, w * 0.07)
    knob.Fill.Solid: knob.Fill.ForeColor.RGB = RGB(255, 202, 40)
    knob.Line.Visible = msoFalse
    knob.Name = "CLG_Knob_" & d.Name
    Set AddDoor = d
End Function

Public Function GenMeCung(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, k As Long, cnt As Long, s As Slide, q As String
    Dim qS() As Slide, dS() As Slide, endS As Slide, doors(0 To 2) As String, order() As Long
    Dim dw As Single, gap As Single, x0 As Single, d As Shape, b As Shape, p As Long

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenMeCung = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u00e2u h\u1ecfi."): Exit Function
        If Len(CellAt(r, 1)) = 0 Then GenMeCung = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 c\u1eeda \u0111\u00fang."): Exit Function
        If Len(CellAt(r, 2)) + Len(CellAt(r, 3)) = 0 Then GenMeCung = U("D\u00f2ng ") & i & U(": c\u1ea7n \u00edt nh\u1ea5t m\u1ed9t c\u1eeda sai."): Exit Function
    Next r
    n = rows.Count
    ReDim qS(1 To n): ReDim dS(1 To n)
    AddIntroSlide title, TX(U("M\u1ed7i ng\u00e3 r\u1ebd l\u00e0 m\u1ed9t c\u00e2u h\u1ecfi, m\u1ed7i c\u1eeda l\u00e0 m\u1ed9t \u0111\u00e1p \u00e1n." & vbCr & "Ch\u1ecdn \u0111\u00fang c\u1eeda \u0111\u1ec3 \u0111i ti\u1ebfp, ch\u1ecdn sai s\u1ebd g\u1eb7p ng\u00f5 c\u1ee5t v\u00e0 ph\u1ea3i quay l\u1ea1i." & vbCr & "V\u01b0\u1ee3t qua t\u1ea5t c\u1ea3 ng\u00e3 r\u1ebd \u0111\u1ec3 ra kh\u1ecfi m\u00ea cung!"), U("Each junction is a question, each door is an answer." & vbCr & "Pick the right door to go on; a wrong door is a dead end." & vbCr & "Pass every junction to get out of the maze!")), th
    ' Tao slide truoc, noi lien ket sau
    For i = 1 To n
        Set qS(i) = NewGameSlide(th)
        Set dS(i) = NewGameSlide(th)
        dS(i).SlideShowTransition.Hidden = msoTrue
    Next i
    AddEndSlide title, th
    Set endS = ActivePresentation.Slides(gAt - 1)

    Randomize
    i = 0
    For Each r In rows
        i = i + 1
        Set s = qS(i)
        AddTitleBar s, title, th, TX(U("Ng\u00e3 r\u1ebd "), U("Junction ")) & i & "/" & n
        q = CellAt(r, 0)
        AddBox s, SW * 0.06, SH * 0.14, SW * 0.88, SH * 0.26, th.Card, q, FitFont(q, SW * 0.84, SH * 0.26, FS(32), 12), th.Text, th, True, -1, th.Primary
        cnt = 0
        For k = 1 To 3
            If Len(CellAt(r, k)) > 0 Then doors(cnt) = CStr(k): cnt = cnt + 1
        Next k
        ReDim order(0 To cnt - 1)
        For k = 0 To cnt - 1
            order(k) = CLng(doors(k))
        Next k
        ShuffleLongs order
        gap = SW * 0.04
        dw = SW * 0.22
        x0 = (SW - cnt * dw - (cnt - 1) * gap) / 2
        For p = 0 To cnt - 1
            k = order(p)
            Set d = AddDoor(s, x0 + p * (dw + gap), SH * 0.44, dw, SH * 0.42, Palette(p + 3), Mid$("ABC", p + 1, 1), CellAt(r, k), th)
            d.Name = "CLG_Door" & (p + 1)
            If k = 1 Then
                If i < n Then LinkToSlide d, qS(i + 1) Else LinkToSlide d, endS
            Else
                LinkToSlide d, dS(i)
            End If
        Next p
        If gCharOn And cnt <= 3 Then DrawExplorer s, x0 * 0.5, SH * 0.96, SH * 0.3, "POINT", i, 1, "CLG_Kid"

        ' Ngo cut (slide an): quay lai nga re
        Set s = dS(i)
        AddTitleBar s, title, th, TX(U("Ng\u00e3 r\u1ebd "), U("Junction ")) & i & "/" & n
        Set b = AddBox(s, SW * 0.2, SH * 0.2, SW * 0.6, SH * 0.24, th.Bad, TX(U("NG\u00d5 C\u1ee4T!"), U("DEAD END!")), FS(54), th.OnPrimary, th)
        b.Line.Visible = msoTrue: b.Line.ForeColor.RGB = RGB(255, 255, 255): b.Line.Weight = 5
        AddBox s, SW * 0.15, SH * 0.5, SW * 0.7, SH * 0.14, th.Card, TX(U("C\u1eeda n\u00e0y kh\u00f4ng d\u1eabn ra ngo\u00e0i. Quay l\u1ea1i ch\u1ecdn c\u1eeda kh\u00e1c nh\u00e9!"), U("This door is a dead end. Go back and try another one!")), FS(22), th.Text, th, False, -1, th.Bad
        Set b = AddBox(s, SW * 0.33, SH * 0.72, SW * 0.34, SH * 0.12, th.Accent, TX(U("\u25c4  Quay l\u1ea1i ng\u00e3 r\u1ebd"), U("\u25c4 Back to junction")), FS(22), th.OnPrimary, th)
        b.Name = "CLG_Back"
        LinkToSlide b, qS(i)
        If gCharOn Then DrawExplorer s, SW * 0.1, SH * 0.96, SH * 0.3, "SAD", i, 1, "CLG_Kid"
    Next r
    GenMeCung = ""
End Function

' ---------------------------------------------------------------------------
'  25. TRUY TIM KHO BAU: ban do nhieu tram, moi tram mot thu thach
' ---------------------------------------------------------------------------
Private Sub StationXY(ByVal j As Long, ByVal n As Long, ByRef x As Single, ByRef y As Single)
    ' Duong di zich zac tu trai sang phai; j = 0 la diem xuat phat, j = n + 1 la kho bau
    x = SW * (0.07 + 0.86 * j / (n + 1))
    If j = 0 Or j = n + 1 Then
        y = SH * 0.55
    ElseIf j Mod 2 = 1 Then
        y = SH * 0.36
    Else
        y = SH * 0.72
    End If
End Sub

Private Function AddChest(ByVal s As Slide, ByVal cx As Single, ByVal cy As Single, ByVal w As Single, ByVal opened As Boolean, ByRef th As ThemeT) As Shape
    Dim body As Shape, lid As Shape, lk As Shape, gem As Shape, k As Long
    Set body = s.Shapes.AddShape(msoShapeRoundedRectangle, cx - w / 2, cy - w * 0.2, w, w * 0.5)
    body.Fill.Solid: body.Fill.ForeColor.RGB = RGB(141, 85, 36)
    body.Line.ForeColor.RGB = RGB(93, 55, 22): body.Line.Weight = 3
    If opened Then
        For k = 0 To 4
            Set gem = s.Shapes.AddShape(IIf(k Mod 2 = 0, msoShapeOval, msoShapeDiamond), cx - w * 0.38 + k * w * 0.16, cy - w * 0.36 - (k Mod 2) * w * 0.06, w * 0.16, w * 0.16)
            gem.Fill.Solid: gem.Fill.ForeColor.RGB = Choose(k + 1, RGB(255, 202, 40), RGB(229, 57, 53), RGB(255, 193, 7), RGB(30, 136, 229), RGB(255, 202, 40))
            gem.Line.Visible = msoFalse
        Next k
        Set lid = s.Shapes.AddShape(msoShapeRoundedRectangle, cx - w / 2, cy - w * 0.62, w, w * 0.2)
    Else
        Set lid = s.Shapes.AddShape(msoShapeRound2SameRectangle, cx - w / 2, cy - w * 0.42, w, w * 0.24)
    End If
    lid.Fill.Solid: lid.Fill.ForeColor.RGB = RGB(166, 104, 48)
    lid.Line.ForeColor.RGB = RGB(93, 55, 22): lid.Line.Weight = 3
    Set lk = s.Shapes.AddShape(msoShapeRoundedRectangle, cx - w * 0.07, cy - w * 0.24, w * 0.14, w * 0.16)
    lk.Fill.Solid: lk.Fill.ForeColor.RGB = RGB(255, 202, 40)
    lk.Line.Visible = msoFalse
    Set AddChest = body
End Function

Public Function GenKhoBau(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, j As Long, k As Long, s As Slide, txt As String
    Dim mapS() As Slide, chS() As Slide, names() As String, tasks() As String, answers() As String
    Dim x As Single, y As Single, x2 As Single, y2 As Single, d As Single, ln As Shape, st As Shape, b As Shape, ans As Shape
    Dim seq As Sequence, finalS As Slide, col As Long

    n = rows.Count
    ReDim names(1 To n): ReDim tasks(1 To n): ReDim answers(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        names(i) = CellAt(r, 0)
        If Len(names(i)) = 0 Then names(i) = TX(U("Tr\u1ea1m "), U("Station ")) & i
        tasks(i) = CellAt(r, 1)
        answers(i) = CellAt(r, 2)
        If Len(tasks(i)) = 0 Then GenKhoBau = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 th\u1eed th\u00e1ch."): Exit Function
    Next r
    ReDim mapS(0 To n - 1): ReDim chS(1 To n)
    AddIntroSlide title, TX(U("Kho b\u00e1u n\u1eb1m \u1edf cu\u1ed1i b\u1ea3n \u0111\u1ed3. Tr\u00ean \u0111\u01b0\u1eddng \u0111i c\u00f3 "), U("The treasure is at the end of the map. On the way there are ")) & n & TX(U(" tr\u1ea1m." & vbCr & "B\u1ea5m v\u00e0o tr\u1ea1m \u0111ang s\u00e1ng \u0111\u1ec3 nh\u1eadn th\u1eed th\u00e1ch, v\u01b0\u1ee3t qua r\u1ed3i quay v\u1ec1 b\u1ea3n \u0111\u1ed3 \u0111i ti\u1ebfp." & vbCr & "Ho\u00e0n th\u00e0nh m\u1ecdi tr\u1ea1m \u0111\u1ec3 m\u1edf kho b\u00e1u!"), U(" stations." & vbCr & "Click the glowing station to get a challenge, then come back to the map." & vbCr & "Complete every station to open the treasure!")), th
    For i = 0 To n - 1
        Set mapS(i) = NewGameSlide(th)
        Set chS(i + 1) = NewGameSlide(th)
    Next i
    Set finalS = NewGameSlide(th)
    AddEndSlide title, th

    d = SH * 0.13
    ' Ban do: tram 1..k da xong, tram k + 1 dang mo
    For k = 0 To n - 1
        Set s = mapS(k)
        AddTitleBar s, title, th, TX(U("\u0110\u00e3 qua "), U("Done ")) & k & "/" & n & TX(U(" tr\u1ea1m"), U(" stations"))
        For j = 0 To n
            StationXY j, n, x, y
            StationXY j + 1, n, x2, y2
            Set ln = s.Shapes.AddLine(x, y, x2, y2)
            ln.Line.Weight = 6
            ln.Line.DashStyle = msoLineRoundDot
            ln.Line.ForeColor.RGB = IIf(j <= k, th.Good, Mix(th.Text, th.Bg, 0.55))
            ln.Name = "CLG_Path" & j
        Next j
        StationXY 0, n, x, y
        Set st = AddBox(s, x - d * 0.6, y - d * 0.3, d * 1.2, d * 0.6, th.Primary, TX(U("XU\u1ea4T PH\u00c1T"), U("START")), FS(11), th.OnPrimary, th)
        StationXY n + 1, n, x, y
        AddChest s, x, y + d * 0.1, d * 1.3, False, th
        For j = 1 To n
            StationXY j, n, x, y
            If j <= k Then
                col = th.Good: txt = U("\u2714")
            ElseIf j = k + 1 Then
                col = th.Accent: txt = CStr(j)
            Else
                col = RGB(176, 176, 176): txt = CStr(j)
            End If
            Set st = AddBox(s, x - d / 2, y - d / 2, d, d, col, txt, FS(26), RGB(255, 255, 255), th, True, msoShapeOval, RGB(255, 255, 255))
            st.Name = "CLG_Station" & j
            Set b = AddLabel(s, x - SW * 0.08, y + d * 0.52, SW * 0.16, SH * 0.08, names(j), FitFont(names(j), SW * 0.16, SH * 0.08, FS(14), 8), th.Text, th, (j = k + 1), ppAlignCenter)
            If j = k + 1 Then
                LinkToSlide st, chS(j)
                ' Tram dang mo nhap nhay nhe khi vao slide
                With s.TimeLine.MainSequence.AddEffect(st, msoAnimEffectFlashBulb, , msoAnimTriggerWithPrevious)
                    .Timing.RepeatCount = 3
                End With
            End If
        Next j
        If gCharOn Then
            ' Nha tham hiem dung tren duong, ngay truoc tram dang mo
            StationXY k + 1, n, x, y
            DrawExplorer s, x - d * 0.95, y + d * 0.45, SH * 0.17, "RUN", k, 1, "CLG_Kid"
        End If
        Set b = AddBox(s, SW * 0.2, SH * 0.88, SW * 0.6, SH * 0.08, th.Card, TX(U("B\u1ea5m v\u00e0o tr\u1ea1m "), U("Click station ")) & (k + 1) & U(" (") & names(k + 1) & TX(U(") \u0111\u1ec3 nh\u1eadn th\u1eed th\u00e1ch"), U(") to get your challenge")), FS(16), th.Text, th, False, -1, th.Accent)
    Next k

    ' Thu thach tung tram
    For i = 1 To n
        Set s = chS(i)
        AddTitleBar s, TX(U("Tr\u1ea1m "), U("Station ")) & i & ": " & names(i), th, title
        AddBox s, SW * 0.06, SH * 0.15, SW * 0.88, SH * 0.42, th.Card, tasks(i), FitFont(tasks(i), SW * 0.84, SH * 0.42, FS(34), 12), th.Text, th, True, -1, Palette(i - 1)
        If Len(answers(i)) > 0 Then
            Set ans = AddBox(s, SW * 0.06, SH * 0.6, SW * 0.88, SH * 0.2, th.Good, answers(i), FitFont(answers(i), SW * 0.84, SH * 0.2, FS(28), 11), th.OnPrimary, th)
            ans.Name = "CLG_Answer"
            Set b = AddBox(s, SW * 0.06, SH * 0.86, SW * 0.22, SH * 0.1, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
            b.Name = "CLG_ShowAnswer"
            Set seq = NewSeq(s)
            TrigClick seq, b, ans, False, msoAnimEffectZoom
        End If
        Set b = AddBox(s, SW * 0.62, SH * 0.86, SW * 0.34, SH * 0.1, th.Accent, IIf(i < n, TX(U("Ho\u00e0n th\u00e0nh, v\u1ec1 b\u1ea3n \u0111\u1ed3  \u25ba"), U("Done, back to map \u25ba")), TX(U("M\u1edf kho b\u00e1u  \u25ba"), U("Open the treasure \u25ba"))), FS(20), th.OnPrimary, th)
        b.Name = "CLG_Back"
        If i < n Then LinkToSlide b, mapS(i) Else LinkToSlide b, finalS
    Next i

    ' Kho bau mo
    Set s = finalS
    AddTitleBar s, title, th
    AddChest s, SW / 2, SH * 0.55, SH * 0.5, True, th
    Set b = AddBox(s, SW * 0.2, SH * 0.15, SW * 0.6, SH * 0.16, th.Good, TX(U("T\u00ccM TH\u1ea4Y KHO B\u00c1U!"), U("TREASURE FOUND!")), FS(44), th.OnPrimary, th)
    b.Line.Visible = msoTrue: b.Line.ForeColor.RGB = RGB(255, 255, 255): b.Line.Weight = 5
    If gCharOn Then
        DrawExplorer s, SW * 0.2, SH * 0.92, SH * 0.4, "CHEER", 0, 1, "CLG_KidL"
        DrawExplorer s, SW * 0.8, SH * 0.92, SH * 0.4, "JUMP", 1, -1, "CLG_KidR"
    Else
        AddStar s, SW * 0.14, SH * 0.5, SH * 0.14, RGB(255, 202, 40), -12
        AddStar s, SW * 0.76, SH * 0.48, SH * 0.14, RGB(255, 202, 40), 12
    End If
    AddNextButton s, th
    GenKhoBau = ""
End Function

' ---------------------------------------------------------------------------
'  26. GIAI MAT THU: dao nguoc, so thay chu, doi chu
' ---------------------------------------------------------------------------
Private Function PlainUpper(ByVal s As String) As String
    PlainUpper = UCase$(Plain(s))
End Function

' 1 dao nguoc, 2 so thay chu, 3 doi chu; 0 neu khong hop le
Private Function CipherKind(ByVal v As String) As Long
    Dim p As String
    p = Plain(Trim$(v))
    If Len(p) = 0 Then CipherKind = 1: Exit Function
    Select Case Left$(p, 1)
        Case "1", "d"
            If Left$(p, 3) = "doi" Then CipherKind = 3 Else CipherKind = 1
        Case "2", "s": CipherKind = 2
        Case "3": CipherKind = 3
    End Select
End Function

Private Function Encode(ByVal msg As String, ByVal kind As Long, ByVal shift As Long) As String
    Dim t As String, i As Long, ch As String, out As String, c As Long, w As Variant, words As Variant, part As String
    t = PlainUpper(msg)
    t = Replace(t, vbCr, " ")
    Select Case kind
        Case 1
            For i = Len(t) To 1 Step -1
                out = out & Mid$(t, i, 1)
            Next i
        Case 2
            t = Trim$(t)
            Do While InStr(1, t, "  ") > 0
                t = Replace(t, "  ", " ")
            Loop
            words = Split(t, " ")
            For Each w In words
                part = ""
                For i = 1 To Len(w)
                    ch = Mid$(w, i, 1)
                    If ch Like "[A-Z]" Then
                        If Len(part) > 0 And Right$(part, 1) <> " " Then part = part & "-"
                        part = part & (Asc(ch) - 64)
                    Else
                        part = part & ch
                    End If
                Next i
                If Len(out) > 0 Then out = out & "  /  "
                out = out & part
            Next w
        Case 3
            For i = 1 To Len(t)
                ch = Mid$(t, i, 1)
                If ch Like "[A-Z]" Then
                    c = ((Asc(ch) - 65 + shift) Mod 26 + 26) Mod 26
                    out = out & Chr$(65 + c)
                Else
                    out = out & ch
                End If
            Next i
    End Select
    Encode = out
End Function

Private Function RuleText(ByVal kind As Long, ByVal shift As Long) As String
    Select Case kind
        Case 1: RuleText = TX(U("Quy t\u1eafc: th\u00f4ng \u0111i\u1ec7p \u0111\u01b0\u1ee3c vi\u1ebft ng\u01b0\u1ee3c t\u1eeb cu\u1ed1i l\u00ean \u0111\u1ea7u (kh\u00f4ng d\u1ea5u)."), U("Rule: the message is written backwards (no accents)."))
        Case 2: RuleText = TX(U("Quy t\u1eafc: m\u1ed7i ch\u1eef c\u00e1i thay b\u1eb1ng s\u1ed1 th\u1ee9 t\u1ef1 trong b\u1ea3ng ch\u1eef c\u00e1i A=1, B=2, C=3... Z=26 (kh\u00f4ng d\u1ea5u). D\u1ea5u / ng\u0103n c\u00e1ch c\u00e1c t\u1eeb."), U("Rule: each letter is replaced by its number, A=1, B=2, C=3... Z=26 (no accents). / separates words."))
        Case 3: RuleText = TX(U("Quy t\u1eafc: m\u1ed7i ch\u1eef c\u00e1i \u0111\u01b0\u1ee3c d\u1eddi \u0111i "), U("Rule: each letter is shifted ")) & shift & TX(U(" b\u01b0\u1edbc trong b\u1ea3ng ch\u1eef c\u00e1i A\u2013Z (kh\u00f4ng d\u1ea5u). Mu\u1ed1n gi\u1ea3i, h\u00e3y d\u1eddi ng\u01b0\u1ee3c l\u1ea1i "), U(" steps along the A\u2013Z alphabet (no accents). To solve, shift back ")) & shift & TX(U(" b\u01b0\u1edbc."), U(" steps."))
    End Select
End Function

Public Function GenMatThu(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, kind As Long, shift As Long, s As Slide, code As String, msg As String, hint As String
    Dim paper As Shape, rule As Shape, ans As Shape, b As Shape, hb As Shape, hs As Shape, seq As Sequence

    shift = CLng(Val(CStr(opts(2))))
    If shift < 1 Or shift > 25 Then GenMatThu = U("T\u00f9y ch\u1ecdn S\u1ed1 b\u01b0\u1edbc d\u1eddi ch\u1eef ph\u1ea3i t\u1eeb 1 \u0111\u1ebfn 25."): Exit Function
    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenMatThu = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 th\u00f4ng \u0111i\u1ec7p."): Exit Function
        If CipherKind(CellAt(r, 1)) = 0 Then GenMatThu = U("D\u00f2ng ") & i & U(": c\u1ed9t C\u00e1ch m\u00e3 h\u00f3a ch\u1ec9 nh\u1eadn 1, 2 ho\u1eb7c 3."): Exit Function
    Next r
    n = rows.Count
    AddIntroSlide title, TX(U("M\u1ed7i m\u1eadt th\u01b0 l\u00e0 m\u1ed9t th\u00f4ng \u0111i\u1ec7p \u0111\u00e3 \u0111\u01b0\u1ee3c m\u00e3 h\u00f3a." & vbCr & "T\u00ecm ra quy t\u1eafc r\u1ed3i gi\u1ea3i m\u00e3. B\u00ed qu\u00e1 th\u00ec b\u1ea5m QUY T\u1eaeC ho\u1eb7c G\u1ee2I \u00dd." & vbCr & "B\u1ea5m GI\u1ea2I M\u00c3 \u0111\u1ec3 xem th\u00f4ng \u0111i\u1ec7p g\u1ed1c."), U("Each secret message is encoded." & vbCr & "Find the rule and decode it. Stuck? Click RULE or HINT." & vbCr & "Click DECODE to see the message.")), th
    i = 0
    For Each r In rows
        i = i + 1
        msg = CellAt(r, 0)
        kind = CipherKind(CellAt(r, 1))
        hint = CellAt(r, 2)
        code = Encode(msg, kind, shift)
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("M\u1eadt th\u01b0 "), U("Message ")) & i & "/" & n
        Set paper = AddBox(s, SW * 0.06, SH * 0.14, SW * 0.88, SH * 0.34, RGB(255, 248, 225), code, FitFont(code, SW * 0.84, SH * 0.32, FS(40), 14), RGB(93, 64, 55), th, True, msoShapeFoldedCorner, RGB(188, 170, 164))
        paper.TextFrame.TextRange.Font.Name = "Consolas"
        paper.Name = "CLG_Code"
        Set rule = AddBox(s, SW * 0.06, SH * 0.51, SW * 0.88, SH * 0.13, th.Card, RuleText(kind, shift), FitFont(RuleText(kind, shift), SW * 0.84, SH * 0.13, FS(20), 10), th.Text, th, False, -1, th.Accent)
        rule.Name = "CLG_Rule"
        Set ans = AddBox(s, SW * 0.06, SH * 0.67, SW * 0.88, SH * 0.17, th.Good, msg, FitFont(msg, SW * 0.84, SH * 0.17, FS(32), 12), th.OnPrimary, th)
        ans.Name = "CLG_Answer"
        Set b = AddBox(s, SW * 0.03, SH * 0.88, SW * 0.17, SH * 0.09, th.Accent, TX(U("QUY T\u1eaeC"), U("RULE")), FS(18), th.OnPrimary, th)
        Set seq = NewSeq(s)
        TrigClick seq, b, rule
        If Len(hint) > 0 Then
            Set hs = AddBox(s, SW * 0.06, SH * 0.51, SW * 0.88, SH * 0.13, th.Card, TX(U("G\u1ee3i \u00fd: "), U("Hint: ")) & hint, FitFont(TX(U("G\u1ee3i \u00fd: "), U("Hint: ")) & hint, SW * 0.84, SH * 0.13, FS(20), 10), th.Text, th, False, -1, th.Primary)
            hs.Name = "CLG_Hint"
            Set hb = AddBox(s, SW * 0.22, SH * 0.88, SW * 0.17, SH * 0.09, th.Primary, TX(U("G\u1ee2I \u00dd"), U("HINT")), FS(18), th.OnPrimary, th)
            Set seq = NewSeq(s)
            TrigClick seq, hb, hs
            TrigAfter seq, hs, 4, True
        End If
        Set b = AddBox(s, SW * 0.41, SH * 0.88, SW * 0.19, SH * 0.09, th.Good, TX(U("GI\u1ea2I M\u00c3"), U("DECODE")), FS(18), th.OnPrimary, th)
        Set seq = NewSeq(s)
        TrigClick seq, b, ans, False, msoAnimEffectZoom
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenMatThu = ""
End Function
