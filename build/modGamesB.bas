Attribute VB_Name = "modGamesB"
' ===========================================================================
'  Tro choi lop hoc - Cac tro CAN macro (chay bang module CLG_Runtime
'  duoc chen vao bai giang): Vong quay may man, Bang diem thi dua
' ===========================================================================
Option Explicit

Private Const PI As Double = 3.14159265358979
Private Const SPIN_SECONDS As Single = 10   ' thoi gian quay (giay)
Private Const SPIN_TURNS As Long = 12        ' so vong quay (so nguyen)

' ---------------------------------------------------------------------------
'  7. VONG QUAY MAY MAN
' ---------------------------------------------------------------------------
Public Function GenVongQuay(ByVal rows As Collection, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, k As Long, steps As Long
    Dim items() As String, names() As Variant, cnt As Long
    Dim s As Slide, cx As Single, cy As Single, rad As Single
    Dim a0 As Double, a1 As Double, a As Double, m As Double, fb As FreeformBuilder
    Dim slice As Shape, lbl As Shape, ring As Shape, wheel As Shape, ptr As Shape, btn As Shape, res As Shape
    Dim lw As Single, lh As Single, txt As String

    n = rows.Count
    ReDim items(0 To n - 1)
    i = 0
    For Each r In rows
        items(i) = CellAt(r, 0)
        If Len(items(i)) = 0 Then GenVongQuay = U("D\u00f2ng ") & (i + 1) & U(": \u00f4 \u0111ang tr\u1ed1ng."): Exit Function
        If InStr(items(i), CellSep()) > 0 Then items(i) = Replace(items(i), CellSep(), " ")
        i = i + 1
    Next r

    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    s.Tags.Add "CLG_ITEMS", Join(items, CellSep())
    s.Tags.Add "CLG_N", CStr(n)

    cx = SW * 0.38: cy = SH * 0.56: rad = SH * 0.4
    ReDim names(0 To 2 * n)
    cnt = 0

    ' Vanh ngoai co den (dung yen, khong quay)
    Dim rim As Shape, bulb As Shape
    Set rim = s.Shapes.AddShape(msoShapeOval, cx - rad * 1.12, cy - rad * 1.12, rad * 2.24, rad * 2.24)
    Paint rim, th.Primary
    rim.Line.Visible = msoTrue: rim.Line.ForeColor.RGB = RGB(255, 255, 255): rim.Line.Weight = 3
    SoftShadow rim, 0.5
    rim.Name = "CLG_WRim"
    For k = 0 To 23
        a = k * 15 * PI / 180
        Set bulb = s.Shapes.AddShape(msoShapeOval, cx + rad * 1.06 * Cos(a) - rad * 0.035, cy + rad * 1.06 * Sin(a) - rad * 0.035, rad * 0.07, rad * 0.07)
        bulb.Fill.Solid
        bulb.Fill.ForeColor.RGB = IIf(k Mod 2 = 0, RGB(255, 255, 255), RGB(255, 213, 79))
        bulb.Line.Visible = msoFalse
        bulb.Name = "CLG_WBulb" & k
    Next k

    ' Vien tron ngoai (giu tam cua nhom dung bang tam vong quay)
    Set ring = s.Shapes.AddShape(msoShapeOval, cx - rad, cy - rad, rad * 2, rad * 2)
    ring.Fill.Solid: ring.Fill.ForeColor.RGB = RGB(255, 255, 255)
    ring.Line.ForeColor.RGB = th.Primary: ring.Line.Weight = 4
    ring.Name = "CLG_WRing"
    names(cnt) = ring.Name: cnt = cnt + 1

    For i = 0 To n - 1
        a0 = -90 + i * 360 / n
        a1 = a0 + 360 / n
        steps = Int((a1 - a0) / 5) + 2
        Set fb = s.Shapes.BuildFreeform(msoEditingAuto, cx, cy)
        For k = 0 To steps
            a = (a0 + (a1 - a0) * k / steps) * PI / 180
            fb.AddNodes msoSegmentLine, msoEditingAuto, cx + rad * Cos(a), cy + rad * Sin(a)
        Next k
        fb.AddNodes msoSegmentLine, msoEditingAuto, cx, cy
        Set slice = fb.ConvertToShape
        slice.Fill.Solid
        slice.Fill.ForeColor.RGB = Palette(IIf(n Mod 6 = 1 And i = n - 1, i + 1, i))
        slice.Line.ForeColor.RGB = RGB(255, 255, 255)
        slice.Line.Weight = 1.5
        slice.Name = "CLG_WSlice" & i
        names(cnt) = slice.Name: cnt = cnt + 1

        ' Nhan chu doc theo ban kinh
        m = (a0 + a1) / 2
        lw = rad * 0.62: lh = FS(18) * 1.6
        txt = items(i)
        Set lbl = s.Shapes.AddTextbox(msoTextOrientationHorizontal, 0, 0, lw, lh)
        StyleText lbl, txt, FitFont(txt, lw, lh, FS(18), 8), BestText(slice.Fill.ForeColor.RGB, slice.Fill.ForeColor.RGB, RGB(255, 255, 255)), th, True, ppAlignCenter
        lbl.TextFrame.WordWrap = msoFalse
        lbl.Width = lw: lbl.Height = lh
        lbl.Left = cx + rad * 0.58 * Cos(m * PI / 180) - lw / 2
        lbl.Top = cy + rad * 0.58 * Sin(m * PI / 180) - lh / 2
        lbl.Rotation = m - 360 * Int(m / 360)
        lbl.Name = "CLG_WLabel" & i
        names(cnt) = lbl.Name: cnt = cnt + 1
    Next i

    ReDim Preserve names(0 To cnt - 1)
    Set wheel = s.Shapes.Range(names).Group
    ' Gop vong quay thanh MOT hinh vector (EMF) de PowerPoint ve lai nhanh khi quay
    Dim pic As Shape
    On Error Resume Next
    wheel.Copy
    Set pic = s.Shapes.PasteSpecial(ppPasteEnhancedMetafile).Item(1)
    On Error GoTo 0
    If Not pic Is Nothing Then
        pic.LockAspectRatio = msoTrue
        pic.Width = wheel.Width
        pic.Left = cx - pic.Width / 2
        pic.Top = cy - pic.Height / 2
        wheel.Delete
        Set wheel = pic
    End If
    wheel.Name = "CLG_WHEEL"

    ' Kim chi (tren dinh)
    Set ptr = s.Shapes.AddShape(msoShapeIsoscelesTriangle, cx - rad * 0.09, cy - rad - rad * 0.1, rad * 0.18, rad * 0.2)
    ptr.Rotation = 180
    Paint ptr, th.Bad
    SoftShadow ptr
    ptr.Line.ForeColor.RGB = RGB(255, 255, 255): ptr.Line.Weight = 2
    ptr.Name = "CLG_POINTER"

    ' Nut quay o tam
    Set btn = AddBox(s, cx - rad * 0.2, cy - rad * 0.2, rad * 0.4, rad * 0.4, th.Primary, TX("QUAY", "SPIN"), FS(20), th.OnPrimary, th, True, msoShapeOval, RGB(255, 255, 255))
    btn.Name = "CLG_SPIN"
    LinkMacro btn, "CLG_QuayVong"

    ' Ket qua
    AddLabel s, SW * 0.72, SH * 0.2, SW * 0.26, SH * 0.08, TX(U("K\u1ebft qu\u1ea3"), U("Result")), FS(22), th.Text, th, True
    Dim resBg As Shape, seq As Sequence, eff As Effect
    ' O "?" dung yen phia sau; o ket qua nam de len, an di khi bat dau quay
    Set resBg = AddBox(s, SW * 0.72, SH * 0.29, SW * 0.26, SH * 0.3, RGB(255, 236, 179), "?", FS(30), th.Text, th)
    resBg.Name = "CLG_RESULT_BG"
    Set res = AddBox(s, SW * 0.72, SH * 0.29, SW * 0.26, SH * 0.3, RGB(255, 193, 7), "?", FS(30), th.Text, th)
    res.Name = "CLG_RESULT"

    ' Hieu ung quay GOC cua PowerPoint (muot nhat): bam QUAY ->
    '   an o ket qua -> vong quay xoay SPIN_TURNS vong trong SPIN_SECONDS giay, cham dan -> hien ket qua
    ' Macro CLG_QuayVong (gan cung nut) chi chon o ngau nhien: dat goc xuat phat cua vong quay
    ' sao cho sau dung so vong tron, kim chi vao o do; va ghi san chu vao o ket qua.
    Set seq = NewSeq(s)
    Set eff = TrigClick(seq, btn, res, True)
    eff.Timing.Duration = 0.01
    Set eff = TrigWith(seq, wheel, False, msoAnimEffectSpin)
    eff.EffectParameters.Amount = 360 * SPIN_TURNS
    eff.Timing.Duration = SPIN_SECONDS
    eff.Timing.Accelerate = 0
    eff.Timing.Decelerate = 1
    Set eff = TrigAfter(seq, res, 0)
    eff.Timing.Duration = 0.4
    If gCharOn Then DrawKid s, SW * 0.075, SH * 0.92, SH * 0.36, TeamColor(2), "POINT", 1, 1, "CLG_Kid"
    AddLabel s, SW * 0.72, SH * 0.62, SW * 0.26, SH * 0.2, TX(U("B\u1ea5m QUAY \u1edf gi\u1eefa v\u00f2ng quay. V\u00f2ng quay ch\u1ea1y kho\u1ea3ng 10 gi\u00e2y. C\u1ea7n l\u01b0u b\u00e0i d\u1ea1ng .pptm v\u00e0 b\u1eadt macro."), U("Click SPIN in the middle of the wheel. It spins for about 10 seconds. Save as .pptm and enable macros.")), FS(12), th.Text, th, False, ppAlignLeft
    AddNextButton s, th
    GenVongQuay = ""
End Function

' ---------------------------------------------------------------------------
'  8. BANG DIEM THI DUA
' ---------------------------------------------------------------------------
' Vuong mien vang (mot hinh tu do), nghieng nhe
Private Function AddCrown(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single) As Shape
    Dim h As Single, ff As FreeformBuilder, shp As Shape
    h = w * 0.7
    Set ff = s.Shapes.BuildFreeform(msoEditingAuto, x, y + h)
    ff.AddNodes msoSegmentLine, msoEditingAuto, x, y + h * 0.2
    ff.AddNodes msoSegmentLine, msoEditingAuto, x + w * 0.27, y + h * 0.55
    ff.AddNodes msoSegmentLine, msoEditingAuto, x + w * 0.5, y
    ff.AddNodes msoSegmentLine, msoEditingAuto, x + w * 0.73, y + h * 0.55
    ff.AddNodes msoSegmentLine, msoEditingAuto, x + w, y + h * 0.2
    ff.AddNodes msoSegmentLine, msoEditingAuto, x + w, y + h
    ff.AddNodes msoSegmentLine, msoEditingAuto, x, y + h
    Set shp = ff.ConvertToShape
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = RGB(255, 193, 7)
    shp.Line.ForeColor.RGB = RGB(230, 140, 0)
    shp.Line.Weight = 1.5
    shp.Rotation = 12
    SoftShadow shp
    Set AddCrown = shp
End Function

Public Function GenBangDiem(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, stp As String
    Dim s As Slide, x As Single, cw As Single, gap As Single, y0 As Single
    Dim nm As Shape, sc As Shape, plus As Shape, minus As Shape, card As Shape, btnReset As Shape, txt As String, kh As Single, crown As Shape

    n = rows.Count
    stp = Trim$(CStr(opts(2)))
    If Len(stp) = 0 Then stp = "1"
    If Not IsNumeric(stp) Then GenBangDiem = U("\u0110i\u1ec3m m\u1ed7i l\u1ea7n b\u1ea5m ph\u1ea3i l\u00e0 m\u1ed9t s\u1ed1."): Exit Function

    Set s = NewGameSlide(th)
    AddTitleBar s, title, th
    s.Tags.Add "CLG_STEP", stp

    gap = SW * 0.02
    cw = (SW * 0.94 - gap * (n - 1)) / n
    y0 = SH * 0.17
    i = 0
    For Each r In rows
        i = i + 1
        x = SW * 0.03 + (i - 1) * (cw + gap)
        txt = CellAt(r, 0)
        Set card = AddBox(s, x, y0, cw, SH * 0.66, th.Card, "", FS(10), th.Text, th, False, -1, TeamColor(i - 1))
        Set nm = AddBox(s, x, y0, cw, SH * 0.13, TeamColor(i - 1), txt, FitFont(txt, cw * 0.9, SH * 0.13, FS(26), 10), RGB(255, 255, 255), th)
        If gCharOn Then
            ' Hoc sinh cam co doi dung ben trai o diem
            kh = cw * 0.36 / 0.64
            If kh > SH * 0.28 Then kh = SH * 0.28
            DrawKidFlag s, x + cw * 0.03 + kh * 0.2, y0 + SH * 0.46, kh, TeamColor(i - 1), i - 1
            Set sc = AddBox(s, x + cw * 0.4, y0 + SH * 0.16, cw * 0.56, SH * 0.3, th.Card, "0", FitFont("000", cw * 0.5, SH * 0.3, FS(80), 20), TeamColor(i - 1), th)
        Else
            Set sc = AddBox(s, x + cw * 0.1, y0 + SH * 0.16, cw * 0.8, SH * 0.3, th.Card, "0", FS(80), TeamColor(i - 1), th)
        End If
        sc.Name = "CLG_SCORE_" & i
        ' Ban 1.5: vuong mien cho doi dang dan dau (an, macro bat khi doi diem)
        Set crown = AddCrown(s, x + cw - SH * 0.1, y0 - SH * 0.045, SH * 0.09)
        crown.Name = "CLG_CROWN_" & i
        crown.Visible = msoFalse
        Set plus = AddBox(s, x + cw * 0.08, y0 + SH * 0.5, cw * 0.4, SH * 0.12, th.Good, "+" & stp, FS(28), th.OnPrimary, th)
        plus.Name = "CLG_PLUS_" & i
        LinkMacro plus, "CLG_CongDiem"
        Set minus = AddBox(s, x + cw * 0.52, y0 + SH * 0.5, cw * 0.4, SH * 0.12, th.Bad, ChrW(8722) & stp, FS(28), th.OnPrimary, th)
        minus.Name = "CLG_MINUS_" & i
        LinkMacro minus, "CLG_TruDiem"
    Next r

    Set btnReset = AddBox(s, SW * 0.03, SH * 0.88, SW * 0.18, SH * 0.09, RGB(117, 117, 117), TX(U("\u0110\u1eb7t l\u1ea1i"), U("Reset")), FS(18), RGB(255, 255, 255), th)
    btnReset.Name = "CLG_RESET"
    LinkMacro btnReset, "CLG_DatLai"
    AddNextButton s, th
    GenBangDiem = ""
End Function
