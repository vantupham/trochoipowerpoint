Attribute VB_Name = "modGamesD"
' ===========================================================================
'  Tro choi lop hoc - Giai doan 2
'  Ghep va sap xep (khong macro): Noi cap, Phan loai, Sap xep thu tu
'  Ngau nhien, thi dua (can macro): Boc tham, Dua ve dich
' ===========================================================================
Option Explicit

' ---------------------------------------------------------------------------
'  16. NOI CAP
' ---------------------------------------------------------------------------
Public Function GenNoiCap(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, k As Long, n As Long, nS As Long, per As Long, sIdx As Long, a0 As Long, cnt As Long
    Dim aTxt() As String, bTxt() As String, order() As Long, posOf() As Long
    Dim s As Slide, la As Shape, rb As Shape, dotL As Shape, dotR As Shape, ln As Shape, ov As Shape, btn As Shape
    Dim seq As Sequence, seqAll As Sequence, eff As Effect, lines() As Shape, ovs() As Shape
    Dim y0 As Single, ih As Single, gap As Single, lx As Single, rx As Single, iw As Single, yA As Single, yB As Single, txt As String
    Dim drag As Boolean, mode As String

    drag = DragOn("NOICAP", opts)
    mode = DropMode(opts)
    n = rows.Count
    ReDim aTxt(1 To n): ReDim bTxt(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        aTxt(i) = CellAt(r, 0): bTxt(i) = CellAt(r, 1)
        If Len(aTxt(i)) = 0 Or Len(bTxt(i)) = 0 Then GenNoiCap = U("D\u00f2ng ") & i & U(": c\u1ea7n nh\u1eadp \u0111\u1ee7 hai v\u1ebf."): Exit Function
    Next r

    nS = Int((n + 5) / 6)
    per = Int((n + nS - 1) / nS)
    If drag Then
        AddIntroSlide title, TX(U("M\u1ed7i v\u1ebf \u1edf c\u1ed9t tr\u00e1i c\u00f3 m\u1ed9t v\u1ebf t\u01b0\u01a1ng \u1ee9ng \u1edf c\u1ed9t ph\u1ea3i." & vbCr & "K\u00e9o v\u1ebf b\u00ean tr\u00e1i th\u1ea3 v\u00e0o v\u1ebf \u0111\u00fang b\u00ean ph\u1ea3i: \u0111\u00fang th\u00ec hi\u1ec7n \u0111\u01b0\u1eddng n\u1ed1i." & vbCr & "B\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 n\u1ed1i t\u1ea5t c\u1ea3."), U("Each item on the left matches one item on the right." & vbCr & "Drag a left item onto its match on the right: a correct match draws a line." & vbCr & "Click ANSWER to match them all.")), th
    Else
        AddIntroSlide title, TX(U("M\u1ed7i v\u1ebf \u1edf c\u1ed9t tr\u00e1i c\u00f3 m\u1ed9t v\u1ebf t\u01b0\u01a1ng \u1ee9ng \u1edf c\u1ed9t ph\u1ea3i." & vbCr & "H\u1ecdc sinh n\u00eau c\u1eb7p gh\u00e9p, gi\u00e1o vi\u00ean b\u1ea5m v\u00e0o v\u1ebf b\u00ean tr\u00e1i \u0111\u1ec3 ki\u1ec3m tra." & vbCr & "B\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 hi\u1ec7n t\u1ea5t c\u1ea3 \u0111\u01b0\u1eddng n\u1ed1i."), U("Each item on the left matches one item on the right." & vbCr & "Students say a pair, the teacher clicks the left item to check." & vbCr & "Click ANSWER to show all the lines.")), th
    End If
    iw = SW * 0.34: lx = SW * 0.05: rx = SW * 0.61
    a0 = 1
    For sIdx = 1 To nS
        cnt = per
        If a0 + cnt - 1 > n Then cnt = n - a0 + 1
        If cnt <= 0 Then Exit For
        ReDim order(0 To cnt - 1): ReDim posOf(0 To cnt - 1): ReDim lines(0 To cnt - 1): ReDim ovs(0 To cnt - 1)
        For k = 0 To cnt - 1
            order(k) = k
        Next k
        If cnt > 1 Then ShuffleLongs order
        For k = 0 To cnt - 1
            posOf(order(k)) = k
        Next k

        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, IIf(nS > 1, TX(U("Ph\u1ea7n "), U("Part ")) & sIdx & "/" & nS, "")
        gap = SH * 0.02
        y0 = SH * 0.15
        ih = (SH * 0.7 - gap * (cnt - 1)) / cnt
        If ih > SH * 0.13 Then ih = SH * 0.13
        For k = 0 To cnt - 1
            ' Ve phai (theo thu tu xao tron)
            txt = bTxt(a0 + order(k))
            Set rb = AddBox(s, rx, y0 + k * (ih + gap), iw, ih, th.Card, txt, FitFont(txt, iw * 0.9, ih, FS(24), 10), th.Text, th, True, -1, th.Primary)
            rb.Name = "CLG_Right" & (k + 1)
            If drag Then
                rb.Tags.Add "CLG_ZONE", CStr(order(k))
                rb.Shadow.Visible = msoFalse
            End If
            Set dotR = s.Shapes.AddShape(msoShapeOval, rx - ih * 0.12, y0 + k * (ih + gap) + ih * 0.38, ih * 0.24, ih * 0.24)
            dotR.Fill.Solid: dotR.Fill.ForeColor.RGB = th.Primary
            dotR.Line.ForeColor.RGB = RGB(255, 255, 255): dotR.Line.Weight = 1.5
            dotR.Name = "CLG_RightDot" & (k + 1)
        Next k
        Set seqAll = Nothing
        For k = 0 To cnt - 1
            txt = aTxt(a0 + k)
            yA = y0 + k * (ih + gap) + ih / 2
            yB = y0 + posOf(k) * (ih + gap) + ih / 2
            Set la = AddBox(s, lx, y0 + k * (ih + gap), iw, ih, Palette(k), txt, FitFont(txt, iw * 0.9, ih, FS(24), 10), RGB(255, 255, 255), th)
            la.Name = "CLG_Left" & (k + 1)
            Set dotL = s.Shapes.AddShape(msoShapeOval, lx + iw - ih * 0.12, yA - ih * 0.12, ih * 0.24, ih * 0.24)
            dotL.Fill.Solid: dotL.Fill.ForeColor.RGB = Palette(k)
            dotL.Line.ForeColor.RGB = RGB(255, 255, 255): dotL.Line.Weight = 1.5
            dotL.Name = "CLG_LeftDot" & (k + 1)
            ' Duong noi va o ben phai to cung mau
            Set ln = s.Shapes.AddLine(lx + iw + ih * 0.12, yA, rx - ih * 0.12, yB)
            ln.Line.ForeColor.RGB = Palette(k): ln.Line.Weight = 4.5
            ln.Name = "CLG_Line" & (k + 1)
            txt = bTxt(a0 + k)
            Set ov = AddBox(s, rx, y0 + posOf(k) * (ih + gap), iw, ih, Palette(k), txt, FitFont(txt, iw * 0.9, ih, FS(24), 10), RGB(255, 255, 255), th)
            ov.Name = "CLG_RightDone" & (k + 1)
            Set lines(k) = ln: Set ovs(k) = ov
            If drag Then
                ' Keo ve trai tha vao ve phai dung: hien duong noi + o phai to mau, ve trai ve cho cu
                ln.Visible = msoFalse: ov.Visible = msoFalse
                ov.Shadow.Visible = msoFalse
                la.Shadow.Visible = msoFalse
                With la
                    .Tags.Add "CLG_DRAG", "1"
                    .Tags.Add "CLG_ANS", CStr(k)
                    .Tags.Add "CLG_OKSHAPE", ln.Name & "|" & ov.Name
                    .Tags.Add "CLG_OKKEEP", "1"
                    .Tags.Add "CLG_X0", CStr(CLng(.Left * 100))
                    .Tags.Add "CLG_Y0", CStr(CLng(.Top * 100))
                End With
                LinkMacro la, "CLG_KeoTha"
            Else
                Set seq = NewSeq(s)
                Set eff = TrigClick(seq, la, ln, False, msoAnimEffectWipe)
                eff.Timing.Duration = 0.5
                On Error Resume Next
                eff.EffectParameters.Direction = msoAnimDirectionLeft
                On Error GoTo 0
                TrigWith seq, ov, False, msoAnimEffectZoom
            End If
        Next k
        Set btn = AddBox(s, SW * 0.05, SH * 0.88, SW * 0.17, SH * 0.09, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
        btn.Name = "CLG_ShowAnswer"
        If drag Then
            ' Ve trai nam tren cung de keo khong bi duong noi che
            For k = 0 To cnt - 1
                s.Shapes("CLG_Left" & (k + 1)).ZOrder msoBringToFront
            Next k
            AddDragControls s, btn, mode, cnt, th
        Else
            Set seq = NewSeq(s)
            For k = 0 To cnt - 1
                If k = 0 Then TrigClick seq, btn, lines(k) Else TrigWith seq, lines(k)
                TrigWith seq, ovs(k)
            Next k
        End If
        AddNextButton s, th
        a0 = a0 + cnt
    Next sIdx
    AddEndSlide title, th
    GenNoiCap = ""
End Function

' ---------------------------------------------------------------------------
'  17. PHAN LOAI
' ---------------------------------------------------------------------------
Public Function GenPhanLoai(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, k As Long, n As Long, nGr As Long, found As Long, cols As Long, nRow As Long
    Dim gName(1 To 4) As String, gCount(1 To 4) As Long, itemG() As Long, itemTxt() As String, rankInG() As Long, order() As Long
    Dim gTxt As String, s As Slide, it As Shape, cp As Shape, bk As Shape, hd As Shape, btn As Shape, seq As Sequence, seqAll As Sequence
    Dim items() As Shape, copies() As Shape
    Dim gap As Single, iw As Single, ih As Single, bx As Single, bw As Single, byy As Single, bh As Single, headH As Single
    Dim sc As Long, sr As Long, slotCols As Long, slotRows As Long, sw1 As Single, sh1 As Single, mx As Long
    Dim drag As Boolean, mode As String

    n = rows.Count
    ReDim itemG(1 To n): ReDim itemTxt(1 To n): ReDim rankInG(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        itemTxt(i) = CellAt(r, 0): gTxt = CellAt(r, 1)
        If Len(itemTxt(i)) = 0 Then GenPhanLoai = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 m\u1ee5c."): Exit Function
        If Len(gTxt) = 0 Then GenPhanLoai = U("D\u00f2ng ") & i & U(": ch\u01b0a ghi t\u00ean nh\u00f3m."): Exit Function
        found = 0
        For k = 1 To nGr
            If Norm(gName(k)) = Norm(gTxt) Then found = k: Exit For
        Next k
        If found = 0 Then
            If nGr = 4 Then GenPhanLoai = U("Tr\u00f2 Ph\u00e2n lo\u1ea1i c\u00f3 t\u1ed1i \u0111a 4 nh\u00f3m (d\u00f2ng ") & i & ").": Exit Function
            nGr = nGr + 1: gName(nGr) = gTxt: found = nGr
        End If
        gCount(found) = gCount(found) + 1
        itemG(i) = found
        rankInG(i) = gCount(found)
    Next r
    If nGr < 2 Then GenPhanLoai = U("C\u1ea7n \u00edt nh\u1ea5t 2 nh\u00f3m kh\u00e1c nhau \u1edf c\u1ed9t Thu\u1ed9c nh\u00f3m."): Exit Function

    drag = DragOn("PHANLOAI", opts)
    mode = DropMode(opts)
    If drag Then
        AddIntroSlide title, TX(U("M\u1ed7i m\u1ee5c thu\u1ed9c v\u1ec1 m\u1ed9t nh\u00f3m." & vbCr & "K\u00e9o t\u1eebng m\u1ee5c th\u1ea3 v\u00e0o \u0111\u00fang gi\u1ecf c\u1ee7a n\u00f3." & vbCr & "Tr\u00ean m\u00e1y t\u00ednh: b\u1ea5m gi\u1eef chu\u1ed9t r\u1ed3i k\u00e9o, ho\u1eb7c b\u1ea5m v\u00e0o m\u1ee5c, di chu\u1ed9t t\u1edbi gi\u1ecf r\u1ed3i b\u1ea5m l\u1ea7n n\u1eefa \u0111\u1ec3 th\u1ea3."), U("Each item belongs to one group." & vbCr & "Drag each item into its basket." & vbCr & "Press and drag, or click an item, move to a basket and click again to drop it.")), th
    Else
        AddIntroSlide title, TX(U("M\u1ed7i m\u1ee5c thu\u1ed9c v\u1ec1 m\u1ed9t nh\u00f3m." & vbCr & "H\u1ecdc sinh n\u00f3i m\u1ee5c \u0111\u00f3 thu\u1ed9c gi\u1ecf n\u00e0o, gi\u00e1o vi\u00ean b\u1ea5m v\u00e0o m\u1ee5c \u0111\u1ec3 \u0111\u01b0a v\u00e0o \u0111\u00fang gi\u1ecf."), U("Each item belongs to one group." & vbCr & "Students say which basket, the teacher clicks the item to move it there.")), th
    End If
    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    ReDim items(1 To n): ReDim copies(1 To n)

    ' Gio cac nhom (phia duoi)
    gap = SW * 0.015
    bw = (SW * 0.92 - gap * (nGr - 1)) / nGr
    byy = SH * 0.47: bh = SH * 0.39: headH = SH * 0.075
    For k = 1 To nGr
        bx = SW * 0.04 + (k - 1) * (bw + gap)
        Set bk = AddBox(s, bx, byy, bw, bh, th.Card, "", FS(10), th.Text, th, False, -1, Palette(k - 1))
        bk.Name = "CLG_Basket" & k
        Set hd = AddBox(s, bx, byy, bw, headH, Palette(k - 1), gName(k), FitFont(gName(k), bw * 0.92, headH, FS(22), 10), RGB(255, 255, 255), th)
        hd.Name = "CLG_BasketHead" & k
        If drag Then
            bk.Tags.Add "CLG_ZONE", CStr(k)
            bk.Shadow.Visible = msoFalse
            DropHint bk, Palette(k - 1), th
            hd.Shadow.Visible = msoFalse
        End If
    Next k

    ' Muc can phan loai (phia tren, xao tron)
    ReDim order(1 To n)
    For i = 1 To n
        order(i) = i
    Next i
    ShuffleLongs order
    cols = IIf(n <= 6, n, IIf(n <= 12, 6, 8))
    nRow = Int((n + cols - 1) / cols)
    iw = (SW * 0.92 - gap * (cols - 1)) / cols
    ih = (SH * 0.3 - SH * 0.015 * (nRow - 1)) / nRow
    If ih > SH * 0.11 Then ih = SH * 0.11
    For i = 1 To n
        k = order(i)
        Set it = AddBox(s, SW * 0.04 + ((i - 1) Mod cols) * (iw + gap), SH * 0.145 + ((i - 1) \ cols) * (ih + SH * 0.015), iw, ih, th.Card, itemTxt(k), FitFont(itemTxt(k), iw * 0.9, ih, FS(22), 9), th.Text, th, True, -1, th.Primary)
        it.Name = "CLG_Item" & k
        Set items(k) = it
    Next i

    ' Ban sao trong gio (an), hien khi bam vao muc
    mx = 0
    For k = 1 To nGr
        If gCount(k) > mx Then mx = gCount(k)
    Next k
    slotCols = IIf(mx <= 4, 1, IIf(mx <= 10, 2, 3))
    slotRows = Int((mx + slotCols - 1) / slotCols)
    sw1 = (bw - SW * 0.012 * (slotCols + 1)) / slotCols
    sh1 = (bh - headH - SH * 0.012 * (slotRows + 1)) / slotRows
    If sh1 > SH * 0.075 Then sh1 = SH * 0.075
    Set seqAll = Nothing
    For i = 1 To n
        k = itemG(i)
        bx = SW * 0.04 + (k - 1) * (bw + gap)
        sc = (rankInG(i) - 1) Mod slotCols
        sr = (rankInG(i) - 1) \ slotCols
        Set cp = AddBox(s, bx + SW * 0.012 + sc * (sw1 + SW * 0.012), byy + headH + SH * 0.012 + sr * (sh1 + SH * 0.012), sw1, sh1, Palette(k - 1), itemTxt(i), FitFont(itemTxt(i), sw1 * 0.92, sh1, FS(18), 8), RGB(255, 255, 255), th)
        cp.Name = "CLG_InBasket" & i
        Set copies(i) = cp
        If drag Then
            ' Keo tha: muc mang dap an (ma gio) va ten o hien ra khi dung
            ' Bo bong do de PowerPoint ve lai nhanh khi keo
            cp.Visible = msoFalse
            cp.Shadow.Visible = msoFalse
            items(i).Shadow.Visible = msoFalse
            With items(i)
                .Tags.Add "CLG_DRAG", "1"
                .Tags.Add "CLG_ANS", CStr(k)
                .Tags.Add "CLG_OKSHAPE", cp.Name
                .Tags.Add "CLG_X0", CStr(CLng(.Left * 100))
                .Tags.Add "CLG_Y0", CStr(CLng(.Top * 100))
            End With
            LinkMacro items(i), "CLG_KeoTha"
        Else
            Set seq = NewSeq(s)
            TrigClick seq, items(i), items(i), True
            TrigWith seq, cp, False, msoAnimEffectZoom
        End If
    Next i

    Set btn = AddBox(s, SW * 0.04, SH * 0.88, SW * 0.18, SH * 0.09, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
    btn.Name = "CLG_ShowAnswer"
    If drag Then
        AddDragControls s, btn, mode, n, th
    Else
        Set seq = NewSeq(s)
        For i = 1 To n
            If i = 1 Then TrigClick seq, btn, items(i), True Else TrigWith seq, items(i), True
            TrigWith seq, copies(i)
        Next i
    End If
    AddNextButton s, th
    AddEndSlide title, th
    GenPhanLoai = ""
End Function

'  Nut va nhan dung chung cho slide keo tha: Kiem tra, Lam lai, diem, chuc mung
' Ban 1.5: vung tha vien net dut kem chu mo "Tha vao day" o day khung
Public Sub DropHint(ByVal shp As Shape, ByVal col As Long, ByRef th As ThemeT)
    On Error Resume Next
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = col
    shp.Line.Weight = 2.25
    shp.Line.DashStyle = msoLineDash
    With shp.TextFrame
        .WordWrap = msoTrue
        .VerticalAnchor = msoAnchorBottom
        .MarginBottom = SH * 0.012
        .TextRange.Text = TX(U("Th\u1ea3 v\u00e0o \u0111\u00e2y"), U("Drop here"))
        .TextRange.ParagraphFormat.Alignment = ppAlignCenter
        .TextRange.Font.Name = th.FontName
        .TextRange.Font.Size = FS(13)
        .TextRange.Font.Bold = msoFalse
        .TextRange.Font.Italic = msoTrue
        .TextRange.Font.Color.RGB = Mix(th.Card, th.Text, 0.4)
    End With
End Sub

Public Sub AddDragControls(ByVal s As Slide, ByVal answerBtn As Shape, ByVal mode As String, ByVal total As Long, ByRef th As ThemeT)
    Dim b As Shape, x As Single
    s.Tags.Add "CLG_DROPMODE", mode
    s.Tags.Add "CLG_TXT_SCORE", TX(U("\u0110\u00fang: "), U("Correct: "))
    LinkMacro answerBtn, "CLG_DapAnKeo"
    x = SW * 0.24
    If mode = "STAY" Then
        Set b = AddBox(s, x, SH * 0.88, SW * 0.16, SH * 0.09, th.Good, TX(U("KI\u1ec2M TRA"), U("CHECK")), FS(18), th.OnPrimary, th)
        b.Name = "CLG_CHECK"
        LinkMacro b, "CLG_KiemTra"
        x = x + SW * 0.18
    End If
    Set b = AddBox(s, x, SH * 0.88, SW * 0.14, SH * 0.09, RGB(117, 117, 117), TX(U("L\u00e0m l\u1ea1i"), U("Reset")), FS(18), RGB(255, 255, 255), th)
    b.Name = "CLG_RESET"
    LinkMacro b, "CLG_LamLai"
    Set b = AddLabel(s, x + SW * 0.15, SH * 0.88, SW * 0.2, SH * 0.09, TX(U("\u0110\u00fang: 0/"), U("Correct: 0/")) & total, FS(20), th.Text, th, True, ppAlignLeft)
    b.Name = "CLG_SCORE"
    DoneCheer s, th, PraiseText(TX(U("Tuy\u1ec7t v\u1eddi! \u0110\u00fang h\u1ebft r\u1ed3i!"), U("Excellent! All correct!")))
End Sub

' Ban 3.5: thong bao "Dung het" la nhan vat nhun nhay kem loi khen (bam de an).
' Goi lai de doi loi khen (Ghep tranh: kem ten tranh)
Public Sub DoneCheer(ByVal s As Slide, ByRef th As ThemeT, ByVal txt As String)
    Dim done As Shape
    On Error Resume Next
    s.Shapes("CLG_DONE").Delete
    On Error GoTo 0
    Set done = AddCheer(s, th, txt, True)
    done.Name = "CLG_DONE"
    done.Visible = msoFalse
    LinkMacro done, "CLG_AnThongBao"
End Sub

' Ban 3.1: slide keo tha chi co mot dap an (Dien tu, Ghep bong, Dem so): bo bang
' thong bao "Dung het" va dong diem (loi khen rieng cua slide da du)
Public Sub DragSingle(ByVal s As Slide)
    On Error Resume Next
    s.Shapes("CLG_DONE").Delete
    s.Shapes("CLG_SCORE").Delete
End Sub

' Muc keo tha: gan tag chung va macro keo
Public Sub MakeDraggable(ByVal shp As Shape, ByVal ans As String, Optional ByVal decoy As Boolean = False)
    With shp
        .Tags.Add "CLG_DRAG", "1"
        .Tags.Add "CLG_ANS", ans
        .Tags.Add "CLG_X0", CStr(CLng(.Left * 100))
        .Tags.Add "CLG_Y0", CStr(CLng(.Top * 100))
        If decoy Then .Tags.Add "CLG_DECOY", "1"
    End With
    LinkMacro shp, "CLG_KeoTha"
End Sub

' Sap xep, cach choi keo tha: the xao tron o tren, o so 1..n o duoi
Private Function SapXepKeo(ByRef itemTxt() As String, ByRef order() As Long, ByVal n As Long, ByVal mode As String, _
                           ByVal title As String, ByRef th As ThemeT) As String
    Dim s As Slide, i As Long, k As Long, cols As Long, nRow As Long, gap As Single, cw As Single, ch As Single
    Dim x As Single, y As Single, card As Shape, slot As Shape, ok As Shape, btn As Shape, txt As String, num As Shape

    AddIntroSlide title, TX(U("C\u00e1c th\u1ebb \u0111ang b\u1ecb x\u00e1o tr\u1ed9n." & vbCr & "K\u00e9o t\u1eebng th\u1ebb th\u1ea3 v\u00e0o \u00f4 s\u1ed1 th\u1ee9 t\u1ef1 \u0111\u00fang \u1edf b\u00ean d\u01b0\u1edbi." & vbCr & "\u0110\u00fang th\u00ec th\u1ebb n\u1eb1m g\u1ecdn trong \u00f4; b\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 x\u1ebfp t\u1ea5t c\u1ea3."), U("The cards are mixed up." & vbCr & "Drag each card into the right numbered slot below." & vbCr & "A correct card stays in its slot; click ANSWER to place them all.")), th
    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    cols = IIf(n <= 5, n, (n + 1) \ 2)
    nRow = IIf(n <= 5, 1, 2)
    gap = SW * 0.015
    cw = (SW * 0.94 - gap * (cols - 1)) / cols
    ch = IIf(nRow = 1, SH * 0.26, SH * 0.15)
    ' O dich danh so (vung tha)
    For i = 1 To n
        x = SW * 0.03 + ((i - 1) Mod cols) * (cw + gap)
        y = SH * IIf(nRow = 1, 0.52, 0.5) + ((i - 1) \ cols) * (ch + SH * 0.02)
        Set slot = s.Shapes.AddShape(msoShapeRoundedRectangle, x, y, cw, ch)
        slot.Fill.Solid: slot.Fill.ForeColor.RGB = Mix(th.Card, th.Bg, 0.5): slot.Fill.Transparency = 0.2
        slot.Line.ForeColor.RGB = th.Primary: slot.Line.Weight = 2.25: slot.Line.DashStyle = msoLineDash
        slot.Name = "CLG_Slot" & i
        DropHint slot, th.Primary, th
        slot.Tags.Add "CLG_ZONE", CStr(i)
        Set num = AddBox(s, x + SW * 0.004, y + SW * 0.004, SH * 0.06, SH * 0.06, th.Primary, CStr(i), FS(16), th.OnPrimary, th, True, msoShapeOval)
        num.TextFrame.MarginLeft = 0: num.TextFrame.MarginRight = 0
        num.Shadow.Visible = msoFalse
        ' The dung nam san trong o (an), hien khi tha dung
        txt = itemTxt(i)
        Set ok = AddBox(s, x + cw * 0.06, y + ch * 0.12, cw * 0.88, ch * 0.8, th.Good, txt, FitFont(txt, cw * 0.8, ch * 0.75, FS(22), 9), th.OnPrimary, th)
        ok.Shadow.Visible = msoFalse
        ok.Name = "CLG_Placed" & i
        ok.Visible = msoFalse
    Next i
    ' The xao tron
    For i = 1 To n
        k = order(i)
        x = SW * 0.03 + ((i - 1) Mod cols) * (cw + gap)
        y = SH * 0.14 + ((i - 1) \ cols) * (ch + SH * 0.02)
        txt = itemTxt(k)
        Set card = AddBox(s, x + cw * 0.06, y, cw * 0.88, ch * 0.8, th.Card, txt, FitFont(txt, cw * 0.8, ch * 0.75, FS(22), 9), th.Text, th, True, -1, Palette(i - 1))
        card.Shadow.Visible = msoFalse
        card.Name = "CLG_Card" & i
        With card
            .Tags.Add "CLG_DRAG", "1"
            .Tags.Add "CLG_ANS", CStr(k)
            .Tags.Add "CLG_OKSHAPE", "CLG_Placed" & k
            .Tags.Add "CLG_X0", CStr(CLng(.Left * 100))
            .Tags.Add "CLG_Y0", CStr(CLng(.Top * 100))
        End With
        LinkMacro card, "CLG_KeoTha"
    Next i
    Set btn = AddBox(s, SW * 0.04, SH * 0.88, SW * 0.18, SH * 0.09, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
    btn.Name = "CLG_ShowAnswer"
    AddDragControls s, btn, mode, n, th
    AddNextButton s, th
    AddEndSlide title, th
    SapXepKeo = ""
End Function

' ---------------------------------------------------------------------------
'  18. SAP XEP THU TU
' ---------------------------------------------------------------------------
Public Function GenSapXep(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, k As Long, n As Long, cols As Long, nRow As Long, tries As Long, same As Boolean
    Dim itemTxt() As String, order() As Long, badges() As Shape
    Dim s As Slide, card As Shape, badge As Shape, btn As Shape, seq As Sequence
    Dim gap As Single, cw As Single, ch As Single, x As Single, y As Single, bd As Single, txt As String

    n = rows.Count
    ReDim itemTxt(1 To n): ReDim badges(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        itemTxt(i) = CellAt(r, 0)
        If Len(itemTxt(i)) = 0 Then GenSapXep = U("D\u00f2ng ") & i & U(": \u0111ang tr\u1ed1ng."): Exit Function
    Next r
    ReDim order(1 To n)
    For i = 1 To n
        order(i) = i
    Next i
    For tries = 1 To 12
        ShuffleLongs order
        same = True
        For i = 1 To n
            If order(i) <> i Then same = False: Exit For
        Next i
        If Not same Then Exit For
    Next tries

    If DragOn("SAPXEP", opts) Then
        GenSapXep = SapXepKeo(itemTxt, order, n, DropMode(opts), title, th)
        Exit Function
    End If
    AddIntroSlide title, TX(U("C\u00e1c th\u1ebb \u0111ang b\u1ecb x\u00e1o tr\u1ed9n." & vbCr & "H\u00e3y s\u1eafp x\u1ebfp ch\u00fang theo \u0111\u00fang th\u1ee9 t\u1ef1." & vbCr & "B\u1ea5m v\u00e0o th\u1ebb \u0111\u1ec3 xem v\u1ecb tr\u00ed \u0111\u00fang, b\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 hi\u1ec7n l\u1ea7n l\u01b0\u1ee3t."), U("The cards are mixed up." & vbCr & "Put them in the right order." & vbCr & "Click a card to see its position, click ANSWER to show the order.")), th
    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    cols = IIf(n <= 5, n, Int((n + 1) / 2))
    nRow = IIf(n <= 5, 1, 2)
    gap = SW * 0.02
    cw = (SW * 0.92 - gap * (cols - 1)) / cols
    ch = IIf(nRow = 1, SH * 0.4, SH * 0.3)
    bd = SH * 0.09
    For i = 1 To n
        k = order(i)
        x = SW * 0.04 + ((i - 1) Mod cols) * (cw + gap)
        y = IIf(nRow = 1, SH * 0.25, SH * 0.18 + ((i - 1) \ cols) * (ch + SH * 0.06))
        txt = itemTxt(k)
        Set card = AddBox(s, x, y, cw, ch, th.Card, txt, FitFont(txt, cw * 0.88, ch * 0.8, FS(26), 10), th.Text, th, True, -1, Palette(i - 1))
        card.Name = "CLG_Card" & i
        Set badge = AddBox(s, x + cw / 2 - bd / 2, y - bd * 0.5, bd, bd, th.Accent, CStr(k), FS(26), th.OnPrimary, th, True, msoShapeOval, RGB(255, 255, 255))
        badge.TextFrame.MarginLeft = 0: badge.TextFrame.MarginRight = 0
        badge.Name = "CLG_Order" & k
        Set badges(k) = badge
        Set seq = NewSeq(s)
        TrigClick seq, card, badge, False, msoAnimEffectZoom
    Next i
    Set btn = AddBox(s, SW * 0.04, SH * 0.88, SW * 0.2, SH * 0.09, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
    btn.Name = "CLG_ShowAnswer"
    Set seq = NewSeq(s)
    For k = 1 To n
        If k = 1 Then TrigClick seq, btn, badges(k), False, msoAnimEffectZoom Else TrigAfter seq, badges(k), 0.25
    Next k
    AddNextButton s, th
    AddEndSlide title, th
    GenSapXep = ""
End Function

' ---------------------------------------------------------------------------
'  19. BOC THAM (macro)
' ---------------------------------------------------------------------------
Public Function GenBocTham(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, items() As String, idxs() As String, rep As String
    Dim s As Slide, body As Shape, slot As Shape, lbl As Shape, box As Shape, res As Shape, btn As Shape, rst As Shape
    Dim picked As Shape, leftL As Shape, seq As Sequence, eff As Effect

    n = rows.Count
    ReDim items(0 To n - 1): ReDim idxs(0 To n - 1)
    i = 0
    For Each r In rows
        items(i) = Replace(CellAt(r, 0), CellSep(), " ")
        If Len(items(i)) = 0 Then GenBocTham = U("D\u00f2ng ") & (i + 1) & U(": \u0111ang tr\u1ed1ng."): Exit Function
        idxs(i) = CStr(i)
        i = i + 1
    Next r
    rep = Norm(CStr(opts(2)))
    If rep = U("c\u00f3") Or rep = "co" Or rep = "c" Or rep = "x" Or rep = "1" Then rep = "1" Else rep = "0"

    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    s.Tags.Add "CLG_ITEMS", Join(items, CellSep())
    s.Tags.Add "CLG_N", CStr(n)
    s.Tags.Add "CLG_REMAIN", Join(idxs, ",")
    s.Tags.Add "CLG_REPEAT", rep
    s.Tags.Add "CLG_COUNT", "0"
    s.Tags.Add "CLG_TXT_EMPTY", TX(U("\u0110\u00e3 b\u1ed1c h\u1ebft!"), U("All names drawn!"))
    s.Tags.Add "CLG_TXT_LEFT", TX(U("C\u00f2n l\u1ea1i: "), U("Left: "))

    ' Hop tham
    Set body = s.Shapes.AddShape(msoShapeRoundedRectangle, SW * 0.05, SH * 0.3, SW * 0.28, SH * 0.42)
    Paint body, th.Primary
    body.Line.Visible = msoTrue: body.Line.ForeColor.RGB = RGB(255, 255, 255): body.Line.Weight = 4
    body.Adjustments(1) = 0.12
    SoftShadow body
    StyleText body, "?", FS(90), BestText(GradTop(th.Primary), GradBottom(th.Primary), RGB(255, 255, 255)), th, True
    body.Name = "CLG_BoxBody"
    Set slot = s.Shapes.AddShape(msoShapeRoundedRectangle, SW * 0.11, SH * 0.27, SW * 0.16, SH * 0.05)
    slot.Fill.Solid: slot.Fill.ForeColor.RGB = Darken(th.Primary, 0.45): slot.Line.Visible = msoFalse
    slot.Adjustments(1) = 0.5
    slot.Name = "CLG_BoxSlot"
    Set lbl = AddBox(s, SW * 0.08, SH * 0.62, SW * 0.22, SH * 0.07, th.Accent, TX(U("H\u1ed8P TH\u0102M"), U("DRAW BOX")), FS(18), th.OnPrimary, th)
    lbl.Name = "CLG_BoxLabel"
    Set box = s.Shapes.Range(Array(body.Name, slot.Name, lbl.Name)).Group
    box.Name = "CLG_BOX"

    ' Ket qua
    AddLabel s, SW * 0.37, SH * 0.15, SW * 0.34, SH * 0.07, TX(U("L\u00e1 th\u0103m"), U("Name slip")), FS(22), th.Text, th, True
    Set res = AddBox(s, SW * 0.37, SH * 0.23, SW * 0.34, SH * 0.36, RGB(255, 193, 7), "?", FS(40), th.Text, th)
    res.Name = "CLG_RESULT"
    Set btn = AddBox(s, SW * 0.07, SH * 0.76, SW * 0.24, SH * 0.11, th.Good, TX(U("B\u1ed0C TH\u0102M"), U("DRAW")), FS(26), th.OnPrimary, th)
    btn.Name = "CLG_DRAW"
    LinkMacro btn, "CLG_BocTham"
    Set leftL = AddLabel(s, SW * 0.37, SH * 0.61, SW * 0.34, SH * 0.07, TX(U("C\u00f2n l\u1ea1i: "), U("Left: ")) & n & "/" & n, FS(20), th.Text, th, True)
    leftL.Name = "CLG_LEFT"

    ' Danh sach da boc
    AddBox s, SW * 0.74, SH * 0.15, SW * 0.23, SH * 0.08, th.Primary, TX(U("\u0110\u00e3 b\u1ed1c"), U("Drawn")), FS(20), th.OnPrimary, th
    Set picked = AddBox(s, SW * 0.74, SH * 0.23, SW * 0.23, SH * 0.6, th.Card, "", FS(14), th.Text, th, False, -1, th.Primary)
    picked.TextFrame.VerticalAnchor = msoAnchorTop
    picked.TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignLeft
    picked.TextFrame.MarginLeft = SW * 0.01
    If n > 12 Then
        On Error Resume Next
        picked.TextFrame2.Column.Number = 2
        On Error GoTo 0
    End If
    picked.Name = "CLG_PICKED"

    Set rst = AddBox(s, SW * 0.37, SH * 0.88, SW * 0.16, SH * 0.09, RGB(117, 117, 117), TX(U("\u0110\u1eb7t l\u1ea1i"), U("Reset")), FS(18), RGB(255, 255, 255), th)
    rst.Name = "CLG_RESET"
    LinkMacro rst, "CLG_BocThamLai"

    ' Bam BOC THAM: hop lac nhe, la tham an roi bat ra (macro da ghi san ten)
    Set seq = NewSeq(s)
    Set eff = TrigClick(seq, btn, res, True)
    eff.Timing.Duration = 0.01
    Set eff = TrigWith(seq, box, False, msoAnimEffectSpin)
    On Error Resume Next
    eff.EffectParameters.Amount = 8
    eff.Timing.Duration = 0.12
    eff.Timing.AutoReverse = msoTrue
    eff.Timing.RepeatCount = 3
    On Error GoTo 0
    Set eff = TrigAfter(seq, res, 0)
    eff.Timing.Duration = 0.01
    Set eff = seq.AddEffect(Shape:=res, effectId:=msoAnimEffectGrowShrink, trigger:=msoAnimTriggerWithPrevious)
    On Error Resume Next
    eff.EffectParameters.Size = 115
    eff.Timing.Duration = 0.25
    eff.Timing.AutoReverse = msoTrue
    On Error GoTo 0
    If gCharOn Then DrawKid s, SW * 0.63, SH * 0.97, SH * 0.27, TeamColor(4), "WAVE", 2, -1, "CLG_Kid"
    AddLabel s, SW * 0.03, SH * 0.9, SW * 0.32, SH * 0.07, TX(U("C\u1ea7n l\u01b0u b\u00e0i d\u1ea1ng .pptm v\u00e0 b\u1eadt macro."), U("Save as .pptm and enable macros.")), FS(12), th.Text, th, False, ppAlignLeft
    AddNextButton s, th
    GenBocTham = ""
End Function

' ---------------------------------------------------------------------------
'  20. DUA VE DICH (macro)
' ---------------------------------------------------------------------------
Public Function GenDuaVeDich(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, k As Long, n As Long, steps As Long, v As String, names() As String
    Dim s As Slide, lane As Shape, nm As Shape, tick As Shape, fin As Shape, flag As Shape, tok As Shape, fwd As Shape, bck As Shape, win As Shape, rst As Shape
    Dim y0 As Single, laneH As Single, gap As Single, x0 As Single, x1 As Single, tk As Single, yC As Single

    v = Trim$(CStr(opts(2)))
    If Len(v) = 0 Then v = "10"
    If Not IsNumeric(v) Then GenDuaVeDich = U("S\u1ed1 b\u01b0\u1edbc v\u1ec1 \u0111\u00edch ph\u1ea3i l\u00e0 m\u1ed9t s\u1ed1."): Exit Function
    steps = CLng(Val(v))
    If steps < 3 Or steps > 30 Then GenDuaVeDich = U("S\u1ed1 b\u01b0\u1edbc v\u1ec1 \u0111\u00edch c\u1ea7n t\u1eeb 3 \u0111\u1ebfn 30."): Exit Function
    n = rows.Count
    ReDim names(0 To n - 1)
    i = 0
    For Each r In rows
        names(i) = Replace(CellAt(r, 0), CellSep(), " ")
        If Len(names(i)) = 0 Then GenDuaVeDich = U("D\u00f2ng ") & (i + 1) & U(": ch\u01b0a c\u00f3 t\u00ean \u0111\u1ed9i."): Exit Function
        i = i + 1
    Next r

    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    gap = SH * 0.015
    y0 = SH * 0.145
    laneH = (SH * 0.72 - gap * (n - 1)) / n
    If laneH > SH * 0.16 Then laneH = SH * 0.16
    tk = laneH * 0.72
    If tk > SH * 0.1 Then tk = SH * 0.1
    ' Nhan vat chay: than cao gan bang lan, rong khoang mot nua chieu cao
    If gCharOn Then tk = laneH * 0.95 * 0.54
    x0 = SW * 0.2
    x1 = SW * 0.8 - tk
    s.Tags.Add "CLG_ITEMS", Join(names, CellSep())
    s.Tags.Add "CLG_N", CStr(n)
    s.Tags.Add "CLG_STEPS", CStr(steps)
    s.Tags.Add "CLG_X0", CStr(CLng(x0))
    s.Tags.Add "CLG_X1", CStr(CLng(x1))
    s.Tags.Add "CLG_TXT_WIN", TX(U(" v\u1ec1 \u0111\u00edch!"), U(" reached the finish!"))

    For i = 1 To n
        yC = y0 + (i - 1) * (laneH + gap) + laneH / 2
        Set lane = s.Shapes.AddShape(msoShapeRoundedRectangle, SW * 0.02, yC - laneH / 2, SW * 0.82, laneH)
        lane.Fill.Solid: lane.Fill.ForeColor.RGB = Mix(th.Card, TeamColor(i - 1), 0.12)
        lane.Line.ForeColor.RGB = TeamColor(i - 1): lane.Line.Weight = 1.5
        lane.Adjustments(1) = 0.3
        lane.Name = "CLG_Lane" & i
        Set nm = AddBox(s, SW * 0.025, yC - laneH * 0.4, SW * 0.16, laneH * 0.8, TeamColor(i - 1), names(i - 1), FitFont(names(i - 1), SW * 0.15, laneH * 0.8, FS(20), 9), RGB(255, 255, 255), th)
        nm.Name = "CLG_Team" & i
        ' Vach chia buoc
        For k = 1 To steps - 1
            Set tick = s.Shapes.AddLine(x0 + tk / 2 + (x1 - x0) * k / steps, yC - laneH * 0.18, x0 + tk / 2 + (x1 - x0) * k / steps, yC + laneH * 0.18)
            tick.Line.ForeColor.RGB = Mix(TeamColor(i - 1), RGB(255, 255, 255), 0.45): tick.Line.Weight = 1.5
            tick.Line.DashStyle = msoLineRoundDot
            tick.Name = "CLG_Tick" & i & "_" & k
        Next k
        ' Mui ten tien, lui
        Set fwd = AddBox(s, SW * 0.855, yC - laneH * 0.4, SW * 0.065, laneH * 0.8, th.Good, "+1", FS(20), th.OnPrimary, th)
        fwd.Name = "CLG_FWD_" & i
        LinkMacro fwd, "CLG_DuaTien"
        Set bck = AddBox(s, SW * 0.925, yC - laneH * 0.4, SW * 0.055, laneH * 0.8, th.Bad, ChrW(8722) & "1", FS(16), th.OnPrimary, th)
        bck.Name = "CLG_BACK_" & i
        LinkMacro bck, "CLG_DuaLui"
        s.Tags.Add "CLG_P_" & i, "0"
    Next i

    ' Vach dich
    Set fin = s.Shapes.AddShape(msoShapeRectangle, x1 + tk + SW * 0.005, y0 - SH * 0.01, SW * 0.012, n * laneH + (n - 1) * gap + SH * 0.02)
    fin.Fill.Patterned msoPatternLargeCheckerBoard
    fin.Fill.ForeColor.RGB = RGB(33, 33, 33): fin.Fill.BackColor.RGB = RGB(255, 255, 255)
    fin.Line.Visible = msoFalse
    fin.Name = "CLG_Finish"
    Set flag = s.Shapes.AddShape(msoShapeFlowchartPunchedTape, x1 + tk + SW * 0.012, y0 - SH * 0.035, SW * 0.04, SH * 0.045)
    flag.Fill.Solid: flag.Fill.ForeColor.RGB = th.Bad: flag.Line.Visible = msoFalse
    flag.Name = "CLG_Flag"

    ' Quan co (dat sau cung de nam tren)
    For i = 1 To n
        yC = y0 + (i - 1) * (laneH + gap) + laneH / 2
        If gCharOn Then
            Set tok = DrawKid(s, x0 + tk / 2, yC + laneH * 0.47, laneH * 0.95, TeamColor(i - 1), "RUN", i - 1, 1, "CLG_TOKEN_" & i)
            KidPlace s, tok, x0, yC - tok.Height / 2
        Else
            Set tok = AddBox(s, x0, yC - tk / 2, tk, tk, TeamColor(i - 1), CStr(i), tk * 0.45, RGB(255, 255, 255), th, True, msoShapeOval, RGB(255, 255, 255))
            tok.TextFrame.MarginLeft = 0: tok.TextFrame.MarginRight = 0
            tok.Name = "CLG_TOKEN_" & i
        End If
    Next i

    Set win = AddBox(s, SW * 0.18, SH * 0.3, SW * 0.64, SH * 0.3, RGB(255, 193, 7), "", FS(40), th.Text, th, True, msoShapeHorizontalScroll)
    win.Name = "CLG_WIN"
    win.Visible = msoFalse

    Set rst = AddBox(s, SW * 0.02, SH * 0.88, SW * 0.16, SH * 0.09, RGB(117, 117, 117), TX(U("\u0110\u1eb7t l\u1ea1i"), U("Reset")), FS(18), RGB(255, 255, 255), th)
    rst.Name = "CLG_RESET"
    LinkMacro rst, "CLG_DuaLai"
    AddLabel s, SW * 0.2, SH * 0.9, SW * 0.5, SH * 0.07, TX(U("B\u1ea5m +1 khi \u0111\u1ed9i tr\u1ea3 l\u1eddi \u0111\u00fang. C\u1ea7n l\u01b0u b\u00e0i d\u1ea1ng .pptm v\u00e0 b\u1eadt macro."), U("Click +1 when a team answers correctly. Save as .pptm and enable macros.")), FS(12), th.Text, th, False, ppAlignLeft
    AddNextButton s, th
    GenDuaVeDich = ""
End Function
