Attribute VB_Name = "modGamesF"
' ===========================================================================
'  Tro choi lop hoc - Giai doan 3, dot 2: Nhan biet (mam non)
'   27. Tim hinh giong nhau   28. Ghep hinh voi bong   29. Dem va chon so
'   30. Cai gi bien mat       31. Nhan biet chu, so, mau
'   32. Nghe tieng doan vat   33. Tim diem khac nhau   34. Gan nhan hinh
'  Nut to, hinh la chinh, 2-4 lua chon, sai thi "thu lai" (khong tru diem).
' ===========================================================================
Option Explicit

Private Function Praise() As String
    Praise = PraiseText("")
    If Len(Praise) > 0 Then Exit Function
    Select Case Int(Rnd() * 4)
        Case 0: Praise = TX(U("Gi\u1ecfi qu\u00e1!"), U("Great job!"))
        Case 1: Praise = TX(U("\u0110\u00fang r\u1ed3i!"), U("Correct!"))
        Case 2: Praise = TX(U("Tuy\u1ec7t v\u1eddi!"), U("Excellent!"))
        Case Else: Praise = TX(U("B\u00e9 gi\u1ecfi l\u1eafm!"), U("Well done!"))
    End Select
End Function

' Ban 3.5: khen bang nhan vat de thuong nhun nhay kem loi khen (mam non: ban thu)
Private Function PraiseStars(ByVal s As Slide, ByRef th As ThemeT) As Shape
    Set PraiseStars = AddCheer(s, th, Praise())
End Function

' ---- Ten mau, ten hinh khoi ---------------------------------------------
Private Function ColorOf(ByVal v As String, ByRef col As Long) As Boolean
    Dim p As String
    p = Trim$(Plain(v))
    If Left$(p, 4) = "mau " Then p = Trim$(Mid$(p, 5))
    ColorOf = True
    Select Case p
        Case "do": col = RGB(229, 57, 53)
        Case "cam": col = RGB(255, 152, 0)
        Case "vang": col = RGB(255, 214, 0)
        Case "xanh la", "xanh la cay", "luc": col = RGB(67, 160, 71)
        Case "xanh", "xanh duong", "xanh da troi", "xanh nuoc bien", "lam": col = RGB(30, 136, 229)
        Case "tim": col = RGB(142, 36, 170)
        Case "hong": col = RGB(240, 98, 146)
        Case "nau": col = RGB(121, 85, 72)
        Case "den": col = RGB(33, 33, 33)
        Case "trang": col = RGB(255, 255, 255)
        Case "xam", "ghi": col = RGB(158, 158, 158)
        Case Else: ColorOf = False
    End Select
End Function

Private Function ShapeOf(ByVal v As String, ByRef st As Long, ByRef wide As Boolean) As Boolean
    Dim p As String
    p = Trim$(Plain(v))
    If Left$(p, 5) = "hinh " Then p = Trim$(Mid$(p, 6))
    ShapeOf = True
    wide = False
    Select Case p
        Case "tron": st = msoShapeOval
        Case "vuong": st = msoShapeRectangle
        Case "tam giac": st = msoShapeIsoscelesTriangle
        Case "chu nhat": st = msoShapeRectangle: wide = True
        Case "sao", "ngoi sao": st = msoShape5pointStar
        Case "trai tim", "tim hinh": st = msoShapeHeart
        Case "thoi": st = msoShapeDiamond
        Case "luc giac": st = msoShapeHexagon
        Case Else: ShapeOf = False
    End Select
End Function

' Mot o lua chon: ten mau -> cham mau; ten hinh khoi -> hinh do; con lai -> the chu / hinh anh
Private Function AddTile(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                         ByVal v As String, ByVal idx As Long, ByRef th As ThemeT) As Shape
    Dim col As Long, st As Long, wide As Boolean, d As Single, shp As Shape, bw As Single, bh As Single
    If ColorOf(v, col) Then
        d = IIf(w < h, w, h) * 0.86
        Set shp = s.Shapes.AddShape(msoShapeOval, x + (w - d) / 2, y + (h - d) / 2, d, d)
        shp.Fill.Solid: shp.Fill.ForeColor.RGB = col
        shp.Line.Visible = msoTrue: shp.Line.ForeColor.RGB = IIf(col = RGB(255, 255, 255), RGB(158, 158, 158), RGB(255, 255, 255)): shp.Line.Weight = 4
        SoftShadow shp
    ElseIf ShapeOf(v, st, wide) Then
        d = IIf(w < h, w, h) * 0.86
        bw = d: bh = d
        If wide Then bw = d * 1.35: bh = d * 0.8
        If bw > w Then bh = bh * w / bw: bw = w
        Set shp = s.Shapes.AddShape(st, x + (w - bw) / 2, y + (h - bh) / 2, bw, bh)
        Paint shp, Palette(idx)
        shp.Line.Visible = msoTrue: shp.Line.ForeColor.RGB = RGB(255, 255, 255): shp.Line.Weight = 3
        SoftShadow shp
    Else
        Set shp = AddBox(s, x, y, w, h, th.Card, v, FitFont(v, w * 0.85, h * 0.85, FS(60), 14), th.Text, th, True, -1, Palette(idx))
    End If
    Set AddTile = shp
End Function

' Hang lua chon: vals(0) la dap an dung. Xao vi tri; bam dung -> vien xanh + loi khen,
' bam sai -> dau X mo roi tu tat. Tra ve hinh dap an dung.
Private Function AddPickRow(ByVal s As Slide, ByRef vals() As String, ByVal x As Single, ByVal y As Single, _
                            ByVal w As Single, ByVal h As Single, ByRef th As ThemeT, Optional ByVal maxPerRow As Long = 4) As Shape
    Dim n As Long, order() As Long, k As Long, i As Long, cols As Long, rws As Long, gap As Single, cw As Single, ch As Single
    Dim tx As Single, ty As Single, t As Shape, ov As Shape, pr As Shape, seq As Sequence, okShp As Shape

    n = UBound(vals) + 1
    ReDim order(0 To n - 1)
    For k = 0 To n - 1
        order(k) = k
    Next k
    ShuffleLongs order
    cols = n
    If cols > maxPerRow Then cols = maxPerRow
    rws = (n + cols - 1) \ cols
    gap = SW * 0.025
    cw = (w - gap * (cols - 1)) / cols
    ch = (h - gap * (rws - 1)) / rws
    If GameLevel(gGame) = "MN" Then
        Set pr = PraiseStars(s, th)
    Else
        Set pr = AddCheer(s, th, Praise())
    End If
    pr.Name = "CLG_Praise"
    For i = 0 To n - 1
        k = order(i)
        tx = x + (i Mod cols) * (cw + gap)
        ty = y + (i \ cols) * (ch + gap)
        Set t = AddTile(s, tx, ty, cw, ch, vals(k), i, th)
        t.Name = "CLG_Tile" & (i + 1)
        Set seq = NewSeq(s)
        If k = 0 Then
            Set ov = s.Shapes.AddShape(msoShapeRoundedRectangle, tx - SW * 0.008, ty - SW * 0.008, cw + SW * 0.016, ch + SW * 0.016)
            ov.Fill.Visible = msoFalse
            ov.Line.Visible = msoTrue: ov.Line.ForeColor.RGB = th.Good: ov.Line.Weight = 8
            ov.Name = "CLG_Ok"
            TrigClick seq, t, ov, False, msoAnimEffectZoom
            TrigWith seq, pr, False, msoAnimEffectZoom
            TrigHop seq, pr
            ' Ban 4.0: loi khen tu an sau khoang 5 giay (khong che ket qua)
            TrigAfter seq, pr, 3.4, True
            Set okShp = t
        Else
            Set ov = s.Shapes.AddShape(msoShapeNoSymbol, tx + cw * 0.3, ty + ch / 2 - cw * 0.2, cw * 0.4, cw * 0.4)
            ov.Fill.Solid: ov.Fill.ForeColor.RGB = th.Bad: ov.Line.Visible = msoFalse
            ov.Name = "CLG_No" & (i + 1)
            TrigClick seq, t, ov
            TrigAfter seq, ov, 0.8, True
        End If
    Next i
    pr.ZOrder msoBringToFront
    Set AddPickRow = okShp
End Function

Private Function NonEmpty(ByVal r As Variant, ByVal c0 As Long, ByVal c1 As Long) As String()
    Dim out() As String, c As Long, n As Long
    ReDim out(0 To c1 - c0)
    For c = c0 To c1
        If Len(CellAt(r, c)) > 0 Then out(n) = CellAt(r, c): n = n + 1
    Next c
    If n = 0 Then n = 1
    ReDim Preserve out(0 To n - 1)
    NonEmpty = out
End Function

Private Function Prompt(ByVal s As Slide, ByVal txt As String, ByRef th As ThemeT) As Shape
    Set Prompt = AddBox(s, SW * 0.06, SH * 0.14, SW * 0.88, SH * 0.14, th.Card, txt, FitFont(txt, SW * 0.84, SH * 0.14, FS(36), 14), th.Text, th, True, -1, th.Primary)
End Function

' ---------------------------------------------------------------------------
'  27. TIM HINH GIONG NHAU
' ---------------------------------------------------------------------------
Public Function GenHinhGiong(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, vals() As String, k As Long, sample As Shape

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenHinhGiong = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 h\u00ecnh m\u1eabu."): Exit Function
        If Len(CellAt(r, 2)) + Len(CellAt(r, 3)) + Len(CellAt(r, 4)) = 0 Then GenHinhGiong = U("D\u00f2ng ") & i & U(": c\u1ea7n \u00edt nh\u1ea5t m\u1ed9t h\u00ecnh kh\u00e1c."): Exit Function
    Next r
    n = rows.Count
    AddIntroSlide title, TX(U("B\u00e9 nh\u00ecn h\u00ecnh m\u1eabu b\u00ean tr\u00e1i." & vbCr & "T\u00ecm h\u00ecnh gi\u1ed1ng h\u1ec7t h\u00ecnh m\u1eabu v\u00e0 b\u1ea5m v\u00e0o nh\u00e9!"), U("Look at the picture on the left." & vbCr & "Find the one that is the same and click it!")), th
    i = 0
    For Each r In rows
        i = i + 1
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, i & "/" & n
        Set sample = AddBox(s, SW * 0.04, SH * 0.2, SW * 0.3, SH * 0.55, th.Card, CellAt(r, 0), FS(60), th.Text, th, True, -1, th.Accent)
        sample.Name = "CLG_Sample"
        AddLabel s, SW * 0.04, SH * 0.77, SW * 0.3, SH * 0.07, TX(U("H\u00ecnh m\u1eabu"), U("Sample")), FS(20), th.Text, th, True, ppAlignCenter
        vals = NonEmpty(r, 1, 4)
        If Len(CellAt(r, 1)) = 0 Then
            ReDim Preserve vals(0 To UBound(vals) + 1)
            For k = UBound(vals) To 1 Step -1
                vals(k) = vals(k - 1)
            Next k
            vals(0) = CellAt(r, 0)
        End If
        AddPickRow s, vals, SW * 0.38, SH * 0.17, SW * 0.58, SH * 0.66, th, 2
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenHinhGiong = ""
End Function

' ---------------------------------------------------------------------------
'  28. GHEP HINH VOI BONG
' ---------------------------------------------------------------------------
Private Function ShadowOf(ByVal r As Variant) As String
    Dim id As Long, cap As String
    If Len(CellAt(r, 1)) > 0 Then
        ShadowOf = CellAt(r, 1)
    ElseIf ImgParse(CellAt(r, 0), id, cap) Then
        ShadowOf = SilToken(id)
    End If
End Function

' Ban 3.1: hang o tha (keo tha). vals(0) la dap an dung. Moi o la mot vung tha;
' muc keo (item) mang dap an "1". Tha dung: hien ban mau that (okVal) tai o dung + loi khen.
Private Sub AddDropRow(ByVal s As Slide, ByRef vals() As String, ByVal okVal As String, ByVal item As Shape, _
                       ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, ByRef th As ThemeT, _
                       Optional ByVal maxPerRow As Long = 4)
    Dim n As Long, order() As Long, k As Long, i As Long, cols As Long, rws As Long, gap As Single, cw As Single, ch As Single
    Dim tx As Single, ty As Single, t As Shape, ok As Shape, pr As Shape
    n = UBound(vals) + 1
    ReDim order(0 To n - 1)
    For k = 0 To n - 1
        order(k) = k
    Next k
    ShuffleLongs order
    cols = n
    If cols > maxPerRow Then cols = maxPerRow
    rws = (n + cols - 1) \ cols
    gap = SW * 0.025
    cw = (w - gap * (cols - 1)) / cols
    ch = (h - gap * (rws - 1)) / rws
    If GameLevel(gGame) = "MN" Then
        Set pr = PraiseStars(s, th)
    Else
        Set pr = AddCheer(s, th, Praise())
    End If
    pr.Name = "CLG_Praise"
    pr.Visible = msoFalse
    For i = 0 To n - 1
        k = order(i)
        tx = x + (i Mod cols) * (cw + gap)
        ty = y + (i \ cols) * (ch + gap)
        Set t = AddTile(s, tx, ty, cw, ch, vals(k), i, th)
        t.Name = "CLG_Tile" & (i + 1)
        t.Tags.Add "CLG_ZONE", IIf(k = 0, "1", "x" & k)
        If k = 0 Then
            Set ok = AddTile(s, tx, ty, cw, ch, okVal, i, th)
            ok.Name = "CLG_OkTile"
            ok.Line.Visible = msoTrue: ok.Line.ForeColor.RGB = th.Good: ok.Line.Weight = 8
            ok.Visible = msoFalse
        End If
    Next i
    pr.ZOrder msoBringToFront
    item.ZOrder msoBringToFront
    MakeDraggable item, "1"
    item.Tags.Add "CLG_OKSHAPE", ok.Name & "|" & pr.Name
End Sub

Public Function GenGhepBong(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, vals() As String, shadows() As String, cand() As Long, j As Long, k As Long
    Dim obj As Shape, drag As Boolean, mode As String, btn As Shape, d As Single

    n = rows.Count
    ReDim shadows(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        shadows(i) = ShadowOf(r)
        If Len(CellAt(r, 0)) = 0 Then GenGhepBong = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 h\u00ecnh."): Exit Function
        If Len(shadows(i)) = 0 Then GenGhepBong = U("D\u00f2ng ") & i & U(": c\u1ed9t H\u00ecnh ch\u01b0a ph\u1ea3i l\u00e0 h\u00ecnh (b\u1ea5m v\u00e0o \u00f4 r\u1ed3i b\u1ea5m Ch\u00e8n h\u00ecnh) n\u00ean kh\u00f4ng t\u1ef1 t\u1ea1o \u0111\u01b0\u1ee3c b\u00f3ng. H\u00e3y ch\u00e8n h\u00ecnh, ho\u1eb7c ch\u00e8n s\u1eb5n \u1ea3nh b\u00f3ng v\u00e0o c\u1ed9t B\u00f3ng."): Exit Function
    Next r
    drag = DragOn("GHEPBONG", opts)
    mode = DropMode(opts)
    If drag Then
        AddIntroSlide title, TX(U("M\u1ed7i con v\u1eadt, \u0111\u1ed3 v\u1eadt \u0111\u1ec1u c\u00f3 m\u1ed9t c\u00e1i b\u00f3ng." & vbCr & "B\u00e9 k\u00e9o h\u00ecnh b\u00ean tr\u00e1i th\u1ea3 v\u00e0o \u0111\u00fang c\u00e1i b\u00f3ng c\u1ee7a n\u00f3 nh\u00e9!"), U("Every animal and object has a shadow." & vbCr & "Drag the picture on the left onto its shadow!")), th
    Else
        AddIntroSlide title, TX(U("M\u1ed7i con v\u1eadt, \u0111\u1ed3 v\u1eadt \u0111\u1ec1u c\u00f3 m\u1ed9t c\u00e1i b\u00f3ng." & vbCr & "B\u00e9 t\u00ecm \u0111\u00fang c\u00e1i b\u00f3ng c\u1ee7a h\u00ecnh b\u00ean tr\u00e1i nh\u00e9!"), U("Every animal and object has a shadow." & vbCr & "Find the shadow of the picture on the left!")), th
    End If
    Randomize
    i = 0
    For Each r In rows
        i = i + 1
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, i & "/" & n
        If drag Then
            ' Hinh keo bang co voi mot o bong (2 cot tren vung ben phai)
            d = (SW * 0.52 - SW * 0.025) / 2
            If d > SH * 0.32 Then d = SH * 0.32
            Set obj = AddBox(s, SW * 0.06, SH * 0.5 - d / 2, d, d, th.Card, CellAt(r, 0), FS(60), th.Text, th, True, -1, th.Accent)
        Else
            Set obj = AddBox(s, SW * 0.04, SH * 0.17, SW * 0.34, SH * 0.66, th.Card, CellAt(r, 0), FS(60), th.Text, th, True, -1, th.Accent)
        End If
        obj.Name = "CLG_Object"
        ' Dap an dung + toi da 2 bong cua cac dong khac
        ReDim vals(0 To IIf(n >= 3, 2, n - 1))
        vals(0) = shadows(i)
        If n > 1 Then
            ReDim cand(0 To n - 2)
            k = 0
            For j = 1 To n
                If j <> i Then cand(k) = j: k = k + 1
            Next j
            ShuffleLongs cand
            For j = 1 To UBound(vals)
                vals(j) = shadows(cand(j - 1))
            Next j
        End If
        If drag Then
            AddDropRow s, vals, CellAt(r, 0), obj, SW * 0.44, SH * 0.17, SW * 0.52, SH * 0.66, th, 2
            Set btn = AddBox(s, SW * 0.04, SH * 0.88, SW * 0.18, SH * 0.09, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
            btn.Name = "CLG_ShowAnswer"
            AddDragControls s, btn, mode, 1, th
            DragSingle s
        Else
            AddPickRow s, vals, SW * 0.44, SH * 0.17, SW * 0.52, SH * 0.66, th, 2
        End If
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenGhepBong = ""
End Function

' ---------------------------------------------------------------------------
'  29. DEM VA CHON SO
' ---------------------------------------------------------------------------
Public Function GenDemSo(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, cnt As Long, vals() As String, k As Long, j As Long
    Dim cols As Long, rws As Long, cw As Single, ch As Single, d As Single, ax As Single, ay As Single, aw As Single, ah As Single
    Dim used As String, cand As Long, it As Shape, drag As Boolean, mode As String, btn As Shape, zone As Shape
    Dim ok As Shape, pr As Shape, card As Shape, order() As Long

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenDemSo = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 \u0111\u1ed3 v\u1eadt."): Exit Function
        cnt = CLng(Val(CellAt(r, 1)))
        If cnt < 1 Or cnt > 10 Then GenDemSo = U("D\u00f2ng ") & i & U(": S\u1ed1 l\u01b0\u1ee3ng ph\u1ea3i t\u1eeb 1 \u0111\u1ebfn 10."): Exit Function
    Next r
    n = rows.Count
    drag = DragOn("DEMSO", opts)
    mode = DropMode(opts)
    If drag Then
        AddIntroSlide title, TX(U("B\u00e9 \u0111\u1ebfm xem tr\u00ean h\u00ecnh c\u00f3 bao nhi\u00eau \u0111\u1ed3 v\u1eadt." & vbCr & "R\u1ed3i k\u00e9o s\u1ed1 \u0111\u00fang th\u1ea3 v\u00e0o \u00f4 d\u1ea5u h\u1ecfi nh\u00e9!"), U("Count the things in the picture." & vbCr & "Then drag the right number into the question box!")), th
    Else
        AddIntroSlide title, TX(U("B\u00e9 \u0111\u1ebfm xem tr\u00ean h\u00ecnh c\u00f3 bao nhi\u00eau \u0111\u1ed3 v\u1eadt." & vbCr & "R\u1ed3i b\u1ea5m v\u00e0o s\u1ed1 \u0111\u00fang nh\u00e9!"), U("Count the things in the picture." & vbCr & "Then click the right number!")), th
    End If
    Randomize
    i = 0
    For Each r In rows
        i = i + 1
        cnt = CLng(Val(CellAt(r, 1)))
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, i & "/" & n
        ' Do vat xep thanh luoi
        ax = SW * 0.06: ay = SH * 0.14: aw = SW * 0.88: ah = SH * 0.46
        cols = IIf(cnt <= 5, cnt, (cnt + 1) \ 2)
        rws = IIf(cnt <= 5, 1, 2)
        cw = aw / cols: ch = ah / rws
        d = IIf(cw < ch, cw, ch) * 0.86
        For k = 0 To cnt - 1
            Set it = AddBox(s, ax + (k Mod cols) * cw + (cw - d) / 2, ay + (k \ cols) * ch + (ch - d) / 2, d, d, th.Card, CellAt(r, 0), FitFont(CellAt(r, 0), d * 0.8, d * 0.8, FS(54), 12), th.Text, th, True, -1, Mix(th.Card, th.Primary, 0.3))
            it.Shadow.Visible = msoFalse
            it.Name = "CLG_Item" & (k + 1)
        Next k
        ' Ba so de chon
        ReDim vals(0 To 2)
        vals(0) = CStr(cnt)
        used = "," & cnt & ","
        For j = 1 To 2
            If Len(CellAt(r, 1 + j)) > 0 And InStr(used, "," & CLng(Val(CellAt(r, 1 + j))) & ",") = 0 Then
                cand = CLng(Val(CellAt(r, 1 + j)))
            Else
                Do
                    cand = cnt + Int(Rnd() * 5) - 2
                Loop While cand < 1 Or cand > 10 Or InStr(used, "," & cand & ",") > 0
            End If
            vals(j) = CStr(cand)
            used = used & cand & ","
        Next j
        If drag Then
            ' O dau hoi (vung tha) ben trai, ba the so ben phai
            Set zone = AddBox(s, SW * 0.06, SH * 0.62, SW * 0.2, SH * 0.23, th.Card, "?", FS(54), th.Primary, th, True, -1, th.Primary)
            zone.Line.DashStyle = msoLineDash: zone.Line.Weight = 2.25
            zone.Name = "CLG_AnswerZone"
            zone.Tags.Add "CLG_ZONE", "1"
            Set ok = AddBox(s, SW * 0.06, SH * 0.62, SW * 0.2, SH * 0.23, th.Good, CStr(cnt), FS(60), th.OnPrimary, th)
            ok.Name = "CLG_OkNumber"
            ok.Visible = msoFalse
            Set pr = PraiseStars(s, th)
            pr.Name = "CLG_Praise"
            pr.Visible = msoFalse
            ReDim order(0 To 2)
            For k = 0 To 2
                order(k) = k
            Next k
            ShuffleLongs order
            For k = 0 To 2
                Set card = AddBox(s, SW * (0.36 + k * 0.2), SH * 0.63, SW * 0.16, SH * 0.21, th.Card, vals(order(k)), FS(54), th.Text, th, True, -1, Palette(k))
                card.Name = "CLG_Num" & (k + 1)
                MakeDraggable card, IIf(order(k) = 0, "1", "0"), (order(k) <> 0)
                If order(k) = 0 Then card.Tags.Add "CLG_OKSHAPE", ok.Name & "|" & pr.Name
            Next k
            Set btn = AddBox(s, SW * 0.04, SH * 0.88, SW * 0.18, SH * 0.09, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
            btn.Name = "CLG_ShowAnswer"
            AddDragControls s, btn, mode, 1, th
            DragSingle s
        Else
            AddPickRow s, vals, SW * 0.16, SH * 0.63, SW * 0.68, SH * 0.22, th
        End If
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenDemSo = ""
End Function

' ---------------------------------------------------------------------------
'  30. CAI GI BIEN MAT
' ---------------------------------------------------------------------------
Public Function GenBienMat(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, vals() As String, gone As Long, k As Long, cnt As Long
    Dim gap As Single, cw As Single, x0 As Single, tiles() As Shape, cur As Shape, btn As Shape, ring As Shape, seq As Sequence, goneShp As Shape

    i = 0
    For Each r In rows
        i = i + 1
        vals = NonEmpty(r, 0, 4)
        If UBound(vals) < 2 Then GenBienMat = U("D\u00f2ng ") & i & U(": c\u1ea7n \u00edt nh\u1ea5t 3 \u0111\u1ed3 v\u1eadt."): Exit Function
        gone = CLng(Val(CellAt(r, 5)))
        If gone < 1 Or gone > 5 Then GenBienMat = U("D\u00f2ng ") & i & U(": c\u1ed9t \u0110\u1ed3 v\u1eadt bi\u1ebfn m\u1ea5t ph\u1ea3i l\u00e0 s\u1ed1 th\u1ee9 t\u1ef1 t\u1eeb 1 \u0111\u1ebfn 5."): Exit Function
        If Len(CellAt(r, gone - 1)) = 0 Then GenBienMat = U("D\u00f2ng ") & i & U(": \u00f4 \u0111\u1ed3 v\u1eadt s\u1ed1 ") & gone & U(" \u0111ang tr\u1ed1ng."): Exit Function
    Next r
    n = rows.Count
    AddIntroSlide title, TX(U("B\u00e9 nh\u00ecn th\u1eadt k\u1ef9 c\u00e1c \u0111\u1ed3 v\u1eadt." & vbCr & "C\u00f4 b\u1ea5m NH\u1eaeM M\u1eaeT: c\u1ea3 l\u1edbp nh\u1eafm m\u1eaft, m\u1ed9t \u0111\u1ed3 v\u1eadt s\u1ebd bi\u1ebfn m\u1ea5t." & vbCr & "M\u1edf m\u1eaft ra v\u00e0 \u0111o\u00e1n xem c\u00e1i g\u00ec \u0111\u00e3 bi\u1ebfn m\u1ea5t!"), U("Look carefully at the things." & vbCr & "The teacher clicks EYES CLOSED: everyone closes their eyes and one thing disappears." & vbCr & "Open your eyes and guess what is missing!")), th
    i = 0
    For Each r In rows
        i = i + 1
        gone = CLng(Val(CellAt(r, 5)))
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, i & "/" & n
        cnt = 0
        For k = 0 To 4
            If Len(CellAt(r, k)) > 0 Then cnt = cnt + 1
        Next k
        gap = SW * 0.025
        cw = (SW * 0.9 - gap * (cnt - 1)) / cnt
        If cw > SH * 0.42 Then cw = SH * 0.42
        x0 = (SW - cnt * cw - (cnt - 1) * gap) / 2
        cnt = 0
        For k = 0 To 4
            If Len(CellAt(r, k)) > 0 Then
                Set cur = AddTile(s, x0 + cnt * (cw + gap), SH * 0.24, cw, cw, CellAt(r, k), cnt, th)
                cur.Name = "CLG_Thing" & (k + 1)
                If k + 1 = gone Then Set goneShp = cur
                cnt = cnt + 1
            End If
        Next k
        ' Man che
        Set cur = AddBox(s, SW * 0.03, SH * 0.13, SW * 0.94, SH * 0.7, th.Primary, TX(U("Nh\u1eafm m\u1eaft l\u1ea1i n\u00e0o!"), U("Close your eyes!")), FS(54), th.OnPrimary, th)
        cur.Name = "CLG_Curtain"
        Set btn = AddBox(s, SW * 0.04, SH * 0.87, SW * 0.24, SH * 0.1, th.Accent, TX(U("NH\u1eaeM M\u1eaeT"), U("EYES CLOSED")), FS(22), th.OnPrimary, th)
        btn.Name = "CLG_Close"
        Set seq = NewSeq(s)
        TrigClick seq, btn, cur, False, msoAnimEffectWipe
        TrigWith seq, goneShp, True
        TrigAfter seq, cur, 1.5, True
        ' Dap an: do vat hien lai, vien xanh
        Set ring = s.Shapes.AddShape(msoShapeRoundedRectangle, goneShp.Left - 8, goneShp.Top - 8, goneShp.Width + 16, goneShp.Height + 16)
        ring.Fill.Visible = msoFalse
        ring.Line.ForeColor.RGB = th.Good: ring.Line.Weight = 8
        ring.Name = "CLG_Ring"
        Set btn = AddBox(s, SW * 0.3, SH * 0.87, SW * 0.2, SH * 0.1, th.Good, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(22), th.OnPrimary, th)
        btn.Name = "CLG_ShowAnswer"
        Set seq = NewSeq(s)
        TrigClick seq, btn, goneShp, False, msoAnimEffectZoom
        TrigWith seq, ring
        cur.ZOrder msoBringToFront
        ' Man che an khi bat dau (chi hien khi bam NHAM MAT)
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenBienMat = ""
End Function

' ---------------------------------------------------------------------------
'  31. NHAN BIET CHU, SO, MAU, HINH KHOI
' ---------------------------------------------------------------------------
Public Function GenNhanBiet(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, vals() As String

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenNhanBiet = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 y\u00eau c\u1ea7u."): Exit Function
        If Len(CellAt(r, 1)) = 0 Then GenNhanBiet = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 \u0111\u00e1p \u00e1n \u0111\u00fang."): Exit Function
        If Len(CellAt(r, 2)) + Len(CellAt(r, 3)) + Len(CellAt(r, 4)) = 0 Then GenNhanBiet = U("D\u00f2ng ") & i & U(": c\u1ea7n \u00edt nh\u1ea5t m\u1ed9t l\u1ef1a ch\u1ecdn sai."): Exit Function
    Next r
    n = rows.Count
    AddIntroSlide title, TX(U("C\u00f4 \u0111\u1ecdc y\u00eau c\u1ea7u, b\u00e9 t\u00ecm v\u00e0 b\u1ea5m v\u00e0o \u0111\u00e1p \u00e1n \u0111\u00fang." & vbCr & "C\u00f3 th\u1ec3 l\u00e0 ch\u1eef c\u00e1i, ch\u1eef s\u1ed1, m\u00e0u s\u1eafc ho\u1eb7c h\u00ecnh kh\u1ed1i."), U("The teacher reads the task, children find and click the answer." & vbCr & "It can be a letter, a number, a colour or a shape.")), th
    i = 0
    For Each r In rows
        i = i + 1
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, i & "/" & n
        Prompt s, CellAt(r, 0), th
        vals = NonEmpty(r, 1, 4)
        AddPickRow s, vals, SW * 0.06, SH * 0.33, SW * 0.88, SH * 0.5, th
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenNhanBiet = ""
End Function

' ---------------------------------------------------------------------------
'  32. NGHE TIENG DOAN VAT (am thanh nhung trong bai)
' ---------------------------------------------------------------------------
Public Function GenNgheTieng(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, vals() As String, id As Long, cap As String, sil As Boolean
    Dim media As Shape, btn As Shape, seq As Sequence, eff As Effect

    i = 0
    For Each r In rows
        i = i + 1
        If Not ImgParseEx(CellAt(r, 0), id, cap, sil) Then GenNgheTieng = U("D\u00f2ng ") & i & U(": c\u1ed9t \u00c2m thanh ch\u01b0a c\u00f3 file \u00e2m thanh. B\u1ea5m v\u00e0o \u00f4 r\u1ed3i b\u1ea5m Ch\u00e8n h\u00ecnh \u0111\u1ec3 ch\u1ecdn file .mp3/.wav."): Exit Function
        If ImgFind(id) Is Nothing Then GenNgheTieng = U("D\u00f2ng ") & i & U(": kh\u00f4ng t\u00ecm th\u1ea5y \u00e2m thanh s\u1ed1 ") & id & ".": Exit Function
        If Not IsAudioShape(ImgFind(id)) Then GenNgheTieng = U("D\u00f2ng ") & i & U(": \u00f4 \u00c2m thanh \u0111ang ch\u1ee9a h\u00ecnh, kh\u00f4ng ph\u1ea3i \u00e2m thanh."): Exit Function
        If Len(CellAt(r, 1)) = 0 Then GenNgheTieng = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 \u0111\u00e1p \u00e1n \u0111\u00fang."): Exit Function
        If Len(CellAt(r, 2)) + Len(CellAt(r, 3)) = 0 Then GenNgheTieng = U("D\u00f2ng ") & i & U(": c\u1ea7n \u00edt nh\u1ea5t m\u1ed9t l\u1ef1a ch\u1ecdn sai."): Exit Function
    Next r
    n = rows.Count
    AddIntroSlide title, TX(U("B\u1ea5m n\u00fat NGHE \u0111\u1ec3 ph\u00e1t \u00e2m thanh." & vbCr & "B\u00e9 l\u1eafng nghe r\u1ed3i ch\u1ecdn \u0111\u00fang con v\u1eadt, \u0111\u1ed3 v\u1eadt nh\u00e9!"), U("Click LISTEN to play the sound." & vbCr & "Listen and choose the right animal or thing!")), th
    i = 0
    For Each r In rows
        i = i + 1
        ImgParseEx CellAt(r, 0), id, cap, sil
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, i & "/" & n
        Set btn = AddBox(s, SW * 0.38, SH * 0.14, SW * 0.24, SH * 0.2, th.Accent, TX(U("\u266a  NGHE"), U("\u266a LISTEN")), FS(34), th.OnPrimary, th, True, msoShapeOval)
        btn.Name = "CLG_Listen"
        Set media = AudCopyTo(id, s)
        If media Is Nothing Then GenNgheTieng = U("D\u00f2ng ") & i & U(": kh\u00f4ng ch\u00e9p \u0111\u01b0\u1ee3c \u00e2m thanh v\u00e0o slide."): Exit Function
        media.Name = "CLG_Sound"
        Set seq = NewSeq(s)
        Set eff = seq.AddEffect(media, msoAnimEffectMediaPlay, , msoAnimTriggerOnShapeClick)
        eff.Timing.TriggerType = msoAnimTriggerOnShapeClick
        eff.Timing.TriggerShape = btn
        vals = NonEmpty(r, 1, 3)
        AddPickRow s, vals, SW * 0.06, SH * 0.4, SW * 0.88, SH * 0.44, th
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenNgheTieng = ""
End Function

' ---------------------------------------------------------------------------
'  Giu vi tri giao vien da keo (vong do, ghim nhan) khi Tao lai
' ---------------------------------------------------------------------------
Private Function OldRel(ByVal rowIdx As Long, ByVal frameName As String, ByVal shpName As String, ByRef rx As Single, ByRef ry As Single) As Boolean
    Dim baseId As String, sl As Slide, f As Shape, t As Shape
    baseId = gCurId
    If Right$(baseId, 4) = "_new" Then baseId = Left$(baseId, Len(baseId) - 4)
    On Error Resume Next
    For Each sl In ActivePresentation.Slides
        If sl.Tags(TAG_ID) = baseId And sl.Tags("CLG_ROW") = CStr(rowIdx) Then
            Set f = Nothing: Set t = Nothing
            Set f = sl.Shapes(frameName)
            Set t = sl.Shapes(shpName)
            If Not f Is Nothing And Not t Is Nothing Then
                If f.Width > 0 And f.Height > 0 Then
                    rx = (t.Left + t.Width / 2 - f.Left) / f.Width
                    ry = (t.Top + t.Height / 2 - f.Top) / f.Height
                    OldRel = True
                    Exit Function
                End If
            End If
        End If
    Next sl
End Function

Private Sub DefaultRel(ByVal k As Long, ByRef rx As Single, ByRef ry As Single)
    rx = 0.2 + 0.3 * ((k - 1) Mod 3)
    ry = 0.22 + 0.28 * (((k - 1) \ 3) Mod 3)
End Sub

' ---------------------------------------------------------------------------
'  33. TIM DIEM KHAC NHAU
' ---------------------------------------------------------------------------
Public Function GenDiemKhac(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, k As Long, m As Long, s As Slide, p1 As Shape, p2 As Shape
    Dim hs As Shape, r1 As Shape, r2 As Shape, star As Shape, seq As Sequence, rx As Single, ry As Single, d As Single
    Dim id As Long, cap As String, w As Single, h As Single, side As Long, pic As Shape

    i = 0
    For Each r In rows
        i = i + 1
        If Not ImgParse(CellAt(r, 0), id, cap) Or Not ImgParse(CellAt(r, 1), id, cap) Then GenDiemKhac = U("D\u00f2ng ") & i & U(": c\u1ea7n ch\u00e8n \u0111\u1ee7 hai tranh (b\u1ea5m v\u00e0o \u00f4 r\u1ed3i b\u1ea5m Ch\u00e8n h\u00ecnh)."): Exit Function
        m = CLng(Val(CellAt(r, 2)))
        If m < 1 Or m > 7 Then GenDiemKhac = U("D\u00f2ng ") & i & U(": S\u1ed1 \u0111i\u1ec3m kh\u00e1c ph\u1ea3i t\u1eeb 1 \u0111\u1ebfn 7."): Exit Function
    Next r
    n = rows.Count
    AddIntroSlide title, TX(U("Hai b\u1ee9c tranh tr\u00f4ng gi\u1ed1ng nhau nh\u01b0ng c\u00f3 v\u00e0i ch\u1ed7 kh\u00e1c." & vbCr & "B\u00e9 t\u00ecm v\u00e0 b\u1ea5m v\u00e0o ch\u1ed7 kh\u00e1c nhau tr\u00ean tranh nh\u00e9!"), U("The two pictures look the same but have a few differences." & vbCr & "Find and click the differences!")), th
    w = SW * 0.46: h = SH * 0.66
    d = SH * 0.12
    i = 0
    For Each r In rows
        i = i + 1
        m = CLng(Val(CellAt(r, 2)))
        Set s = NewGameSlide(th)
        s.Tags.Add "CLG_ROW", CStr(i)
        AddTitleBar s, title, th, TX(U("T\u00ecm "), U("Find ")) & m & TX(U(" \u0111i\u1ec3m kh\u00e1c nhau"), U(" differences"))
        Set p1 = AddBox(s, SW * 0.03, SH * 0.14, w, h, RGB(255, 255, 255), CellAt(r, 0), FS(20), th.Text, th, False, msoShapeRectangle, th.Primary)
        p1.Name = "CLG_Pic1"
        Set p2 = AddBox(s, SW * 0.51, SH * 0.14, w, h, RGB(255, 255, 255), CellAt(r, 1), FS(20), th.Text, th, False, msoShapeRectangle, th.Primary)
        p2.Name = "CLG_Pic2"
        For k = 1 To m
            If Not OldRel(i, "CLG_Pic2", "CLG_Ring2_" & k, rx, ry) Then DefaultRel k, rx, ry
            Set r2 = s.Shapes.AddShape(msoShapeOval, p2.Left + rx * w - d / 2, p2.Top + ry * h - d / 2, d, d)
            r2.Fill.Visible = msoFalse
            r2.Line.ForeColor.RGB = RGB(229, 57, 53): r2.Line.Weight = 5
            r2.Name = "CLG_Ring2_" & k
            Set r1 = r2.Duplicate.Item(1)
            r1.Left = p1.Left + rx * w - d / 2: r1.Top = r2.Top
            r1.Name = "CLG_Ring1_" & k
            Set star = s.Shapes.AddShape(msoShape5pointStar, SW * 0.03 + (k - 1) * SH * 0.085, SH * 0.82, SH * 0.075, SH * 0.075)
            star.Fill.Solid: star.Fill.ForeColor.RGB = RGB(255, 193, 7): star.Line.Visible = msoFalse
            star.Name = "CLG_Found" & k
            ' Vung bam trong suot tren ca hai tranh
            For side = 1 To 2
                Set pic = IIf(side = 1, p1, p2)
                Set hs = s.Shapes.AddShape(msoShapeOval, pic.Left + rx * w - d / 2, p2.Top + ry * h - d / 2, d, d)
                hs.Fill.Solid: hs.Fill.ForeColor.RGB = RGB(255, 255, 255): hs.Fill.Transparency = 0.99
                hs.Line.Visible = msoFalse
                hs.Name = "CLG_Spot" & side & "_" & k
                Set seq = NewSeq(s)
                TrigClick seq, hs, r2, False, msoAnimEffectZoom
                TrigWith seq, r1, False, msoAnimEffectZoom
                TrigWith seq, star, False, msoAnimEffectZoom
            Next side
            r1.ZOrder msoBringToFront
            r2.ZOrder msoBringToFront
        Next k
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenDiemKhac = ""
End Function

' ---------------------------------------------------------------------------
'  34. GAN NHAN HINH (anh dan vao slide nhap lieu, giong Manh ghep)
' ---------------------------------------------------------------------------
Public Function GenGanNhan(ByVal inS As Slide, ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, s As Slide, src As Shape, pic As Shape, frame As Shape, rng As ShapeRange
    Dim labels() As String, order() As Long, k As Long, rx As Single, ry As Single, pin As Shape, lab As Shape, bank As Shape, ov As Shape
    Dim seq As Sequence, btnAll As Shape, d As Single, bh As Single, txt As String, fx As Single, fy As Single, fw As Single, fh As Single
    Dim drag As Boolean, mode As String, zone As Shape

    Set src = FindPicture(inS)
    If src Is Nothing Then GenGanNhan = U("H\u00e3y d\u00e1n (Ctrl+V) h\u00ecnh c\u1ea7n g\u1eafn nh\u00e3n v\u00e0o slide nh\u1eadp li\u1ec7u tr\u01b0\u1edbc khi t\u1ea1o."): Exit Function
    n = rows.Count
    ReDim labels(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        labels(i) = CellAt(r, 0)
        If Len(labels(i)) = 0 Then GenGanNhan = U("D\u00f2ng ") & i & U(": ch\u01b0a c\u00f3 nh\u00e3n."): Exit Function
    Next r
    drag = DragOn("GANNHAN", opts)
    mode = DropMode(opts)
    If drag Then
        AddIntroSlide title, TX(U("M\u1ed7i s\u1ed1 tr\u00ean h\u00ecnh l\u00e0 m\u1ed9t b\u1ed9 ph\u1eadn c\u1ea7n g\u1ecdi t\u00ean." & vbCr & "K\u00e9o t\u00ean trong ng\u00e2n h\u00e0ng t\u1eeb b\u00ean ph\u1ea3i th\u1ea3 v\u00e0o \u0111\u00fang v\u00f2ng tr\u00f2n c\u00f3 s\u1ed1." & vbCr & "\u0110\u00fang th\u00ec nh\u00e3n hi\u1ec7n c\u1ea1nh s\u1ed1; b\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 hi\u1ec7n t\u1ea5t c\u1ea3."), U("Each number on the picture marks a part to name." & vbCr & "Drag a word from the word bank onto the right numbered circle." & vbCr & "A right word shows as a label; click ANSWER to show all.")), th
    Else
    AddIntroSlide title, TX(U("M\u1ed7i s\u1ed1 tr\u00ean h\u00ecnh l\u00e0 m\u1ed9t b\u1ed9 ph\u1eadn c\u1ea7n g\u1ecdi t\u00ean." & vbCr & "Ch\u1ecdn t\u00ean \u0111\u00fang trong ng\u00e2n h\u00e0ng t\u1eeb b\u00ean ph\u1ea3i, b\u1ea5m v\u00e0o s\u1ed1 \u0111\u1ec3 ki\u1ec3m tra." & vbCr & "B\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 hi\u1ec7n t\u1ea5t c\u1ea3 nh\u00e3n."), U("Each number on the picture marks a part to name." & vbCr & "Choose the right word from the word bank, click the number to check." & vbCr & "Click ANSWER to show all labels.")), th
    End If
    Set s = NewGameSlide(th)
    s.Tags.Add "CLG_ROW", "1"
    AddTitleBar s, title, th, n & TX(U(" nh\u00e3n"), U(" labels"))
    fx = SW * 0.03: fy = SH * 0.14: fw = SW * 0.62: fh = SH * 0.72
    Set frame = AddBox(s, fx, fy, fw, fh, RGB(255, 255, 255), "", FS(12), th.Text, th, False, msoShapeRectangle, th.Primary)
    frame.Name = "CLG_Frame"
    src.Copy
    Set rng = s.Shapes.Paste
    Set pic = rng(1)
    pic.LockAspectRatio = msoTrue
    If pic.Width / pic.Height > fw / fh Then pic.Width = fw * 0.96 Else pic.Height = fh * 0.96
    pic.Left = fx + (fw - pic.Width) / 2
    pic.Top = fy + (fh - pic.Height) / 2
    pic.Name = "CLG_Picture"
    ' Ngan hang tu (xao tron)
    ReDim order(0 To n - 1)
    For k = 0 To n - 1
        order(k) = k + 1
    Next k
    ShuffleLongs order
    bh = (SH * 0.6 - SH * 0.012 * (n - 1)) / n
    If bh > SH * 0.08 Then bh = SH * 0.08
    AddLabel s, SW * 0.68, SH * 0.14, SW * 0.29, SH * 0.06, TX(U("Ng\u00e2n h\u00e0ng t\u1eeb"), U("Word bank")), FS(18), th.Text, th, True, ppAlignCenter
    Dim bankShp() As Shape
    ReDim bankShp(1 To n)
    For k = 0 To n - 1
        Set bank = AddBox(s, SW * 0.68, SH * 0.21 + k * (bh + SH * 0.012), SW * 0.29, bh, th.Card, labels(order(k)), FitFont(labels(order(k)), SW * 0.27, bh, FS(20), 9), th.Text, th, True, -1, Palette(k))
        bank.Name = "CLG_Bank" & order(k)
        Set bankShp(order(k)) = bank
    Next k
    Set btnAll = AddBox(s, SW * 0.68, SH * 0.87, SW * IIf(drag, 0.13, 0.29), SH * 0.1, th.Primary, TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), FS(20), th.OnPrimary, th)
    btnAll.Name = "CLG_ShowAll"
    d = SH * 0.075
    Dim allSeq As Sequence
    If drag Then
        ' Keo tha: vong tron net dut quanh moi ghim la vung tha; nhan dung hien canh ghim
        For k = 1 To n
            If Not OldRel(1, "CLG_Frame", "CLG_Pin" & k, rx, ry) Then DefaultRel k, rx, ry
            Set zone = s.Shapes.AddShape(msoShapeOval, fx + rx * fw - d * 1.25, fy + ry * fh - d * 1.25, d * 2.5, d * 2.5)
            zone.Fill.Solid: zone.Fill.ForeColor.RGB = RGB(255, 255, 255): zone.Fill.Transparency = 0.6
            zone.Line.Visible = msoTrue: zone.Line.ForeColor.RGB = th.Accent: zone.Line.Weight = 2: zone.Line.DashStyle = msoLineDash
            zone.Name = "CLG_PinZone" & k
            zone.Tags.Add "CLG_ZONE", CStr(k)
            zone.Tags.Add "CLG_ONE", "1"
            Set pin = AddBox(s, fx + rx * fw - d / 2, fy + ry * fh - d / 2, d, d, th.Accent, CStr(k), FS(18), th.OnPrimary, th, True, msoShapeOval, RGB(255, 255, 255))
            pin.TextFrame.MarginLeft = 0: pin.TextFrame.MarginRight = 0
            pin.Name = "CLG_Pin" & k
            txt = k & ". " & labels(k)
            Set lab = AddBox(s, pin.Left + d * 1.1, pin.Top - d * 0.05, SW * 0.18, d * 1.1, th.Good, txt, FitFont(txt, SW * 0.17, d * 1.1, FS(16), 8), th.OnPrimary, th)
            If lab.Left + lab.Width > fx + fw Then lab.Left = pin.Left - lab.Width - d * 0.1
            lab.Name = "CLG_Label" & k
            lab.Visible = msoFalse
        Next k
        For k = 1 To n
            MakeDraggable bankShp(k), CStr(k)
            bankShp(k).Tags.Add "CLG_OKSHAPE", "CLG_Label" & k
            bankShp(k).ZOrder msoBringToFront
        Next k
        AddDragControls s, btnAll, mode, n, th
        AddNextButton s, th
        AddEndSlide title, th
        GenGanNhan = ""
        Exit Function
    End If
    For k = 1 To n
        If Not OldRel(1, "CLG_Frame", "CLG_Pin" & k, rx, ry) Then DefaultRel k, rx, ry
        Set pin = AddBox(s, fx + rx * fw - d / 2, fy + ry * fh - d / 2, d, d, th.Accent, CStr(k), FS(18), th.OnPrimary, th, True, msoShapeOval, RGB(255, 255, 255))
        pin.TextFrame.MarginLeft = 0: pin.TextFrame.MarginRight = 0
        pin.Name = "CLG_Pin" & k
        txt = k & ". " & labels(k)
        Set lab = AddBox(s, pin.Left + d * 1.1, pin.Top - d * 0.05, SW * 0.18, d * 1.1, th.Good, txt, FitFont(txt, SW * 0.17, d * 1.1, FS(16), 8), th.OnPrimary, th)
        If lab.Left + lab.Width > fx + fw Then lab.Left = pin.Left - lab.Width - d * 0.1
        lab.Name = "CLG_Label" & k
        Set ov = AddBox(s, bankShp(k).Left, bankShp(k).Top, bankShp(k).Width, bankShp(k).Height, RGB(158, 158, 158), labels(k), bankShp(k).TextFrame.TextRange.Font.Size, RGB(255, 255, 255), th)
        ov.TextFrame2.TextRange.Font.Strike = msoSingleStrike
        ov.Name = "CLG_BankUsed" & k
        Set seq = NewSeq(s)
        TrigClick seq, pin, lab, False, msoAnimEffectZoom
        TrigWith seq, ov
    Next k
    ' Nut DAP AN: mot trinh tu rieng, tao sau cung (xen ke hai trinh tu tuong tac
    ' trong cung vong lap lam PowerPoint bao "Sequence: Invalid request")
    Set allSeq = NewSeq(s)
    For k = 1 To n
        Set lab = s.Shapes("CLG_Label" & k)
        Set ov = s.Shapes("CLG_BankUsed" & k)
        If k = 1 Then TrigClick allSeq, btnAll, lab Else TrigWith allSeq, lab
        TrigWith allSeq, ov
    Next k
    For k = 1 To n
        s.Shapes("CLG_Pin" & k).ZOrder msoBringToFront
    Next k
    AddNextButton s, th
    AddEndSlide title, th
    GenGanNhan = ""
End Function
