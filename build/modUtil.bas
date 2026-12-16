Attribute VB_Name = "modUtil"
' ===========================================================================
'  Tro choi lop hoc - Tien ich chung
'  Ghi chu: moi chuoi tieng Viet viet trong U("...") va duoc tools/escape_vn.py
'  chuyen thanh ma \uXXXX de file .bas chi con ky tu ASCII (tranh loi font VBE).
' ===========================================================================
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
#Else
Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As Long, ByVal lpText As Long, ByVal lpCaption As Long, ByVal uType As Long) As Long
#End If

Public Const TAG_KIND As String = "CLG_KIND"     ' INPUT | GAME
Public Const TAG_GAME As String = "CLG_GAME"     ' ma tro choi
Public Const TAG_ID As String = "CLG_ID"         ' ma dinh danh mot tro choi
Public Const TAG_ROLE As String = "CLG_ROLE"     ' DATA | OPTS (bang tren slide nhap lieu)
Public Const TAG_DATA As String = "CLG_DATA"     ' du lieu da tuan tu hoa

Public Type ThemeT
    Label As String
    Bg As Long
    Bg2 As Long
    Deco As Long          ' 0 duong ke, 1 bong bong + ngoi sao, 2 bong nuoc, 3 la cay
    Primary As Long
    Accent As Long
    Good As Long
    Bad As Long
    Text As Long
    OnPrimary As Long
    Card As Long
    FontName As String
    Rounded As Boolean
    Flat As Boolean       ' True: hinh to mot mau (khong chuyen sac) de chu trang ro nhat
    Big As Single         ' he so co chu (Mam non 1.12)
End Type

' Dat theo chu de cua slide dang ve (DecorateSlide)
Public gFlatFill As Boolean

' Kich thuoc slide hien tai (diem)
Public SW As Single
' He so co chu cua chu de dang tao (Mam non chu to hon); bang nhap lieu dung 1
Public gFontBoost As Single
Public SH As Single

' ---------------------------------------------------------------------------
'  Chuoi Unicode
' ---------------------------------------------------------------------------
Public Function U(ByVal s As String) As String
    Dim i As Long, n As Long, out As String
    n = Len(s)
    i = 1
    Do While i <= n
        If Mid$(s, i, 2) = "\u" And i + 5 <= n Then
            out = out & ChrW(CLng("&H" & Mid$(s, i + 2, 4)))
            i = i + 6
        Else
            out = out & Mid$(s, i, 1)
            i = i + 1
        End If
    Loop
    U = out
End Function

' Hop thoai hien thi duoc tieng Viet (MsgBox cua VBA khong hien Unicode)
Public Function Say(ByVal text As String, Optional ByVal flags As Long = 64) As Long
    Dim caption As String
    caption = U("Tr\u00f2 ch\u01a1i l\u1edbp h\u1ecdc")
    Say = MessageBoxW(0, StrPtr(text), StrPtr(caption), flags)
End Function

Public Function AskYesNo(ByVal text As String) As Boolean
    AskYesNo = (Say(text, 4 Or 32) = 6)
End Function

' Chuan hoa: cat khoang trang, chu thuong
Public Function Norm(ByVal s As String) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, Chr(11), " ")
    Norm = LCase$(Trim$(s))
End Function

Public Function CleanText(ByVal s As String) As String
    s = Replace(s, Chr(13) & Chr(10), Chr(13))
    s = Replace(s, Chr(10), Chr(13))
    s = Replace(s, Chr(11), Chr(13))
    Do While Right$(s, 1) = Chr(13)
        s = Left$(s, Len(s) - 1)
    Loop
    CleanText = Trim$(s)
End Function

' ---------------------------------------------------------------------------
'  Chu de giao dien
' ---------------------------------------------------------------------------
Public Function GetTheme(ByVal themeName As String) As ThemeT
    Dim t As ThemeT, n As String
    n = Norm(themeName)
    t.OnPrimary = RGB(255, 255, 255)
    t.Card = RGB(255, 255, 255)
    ' Ban 1.3: moi giao dien dung Segoe UI (co san tu Windows 7, du dau tieng Viet) va to phang
    t.FontName = "Segoe UI"
    t.Rounded = True
    t.Big = 1
    If HasWord(n, U("m\u1ea7m non"), "mam non") Then
        ' Mam non: mau tuoi, bo tron, chu to hon
        t.Label = U("M\u1ea7m non")
        t.Flat = True
        t.Bg = RGB(225, 245, 254): t.Bg2 = RGB(255, 249, 196)
        t.Primary = RGB(200, 60, 0): t.Accent = RGB(106, 27, 154)
        t.Good = RGB(46, 125, 50): t.Bad = RGB(198, 40, 40)
        t.Text = RGB(55, 71, 79)
        t.Deco = 1
        t.Big = 1.12
    ElseIf HasWord(n, U("ti\u1ec3u h\u1ecdc"), "tieu hoc") Then
        t.Label = U("Ti\u1ec3u h\u1ecdc")
        t.Bg = RGB(227, 242, 253): t.Bg2 = RGB(255, 236, 179)
        t.Primary = RGB(13, 71, 161): t.Accent = RGB(191, 54, 12)
        t.Good = RGB(27, 94, 32): t.Bad = RGB(183, 28, 28)
        t.Text = RGB(26, 35, 126)
        t.Deco = 1
    ElseIf HasWord(n, U("trung h\u1ecdc"), "trung hoc") Then
        t.Label = U("Trung h\u1ecdc")
        t.Bg = RGB(245, 246, 248): t.Bg2 = RGB(225, 229, 236)
        t.Primary = RGB(55, 71, 79): t.Accent = RGB(0, 105, 92)
        t.Good = RGB(27, 94, 32): t.Bad = RGB(183, 28, 28)
        t.Text = RGB(33, 33, 33)
        t.FontName = "Segoe UI"
        t.Deco = 0
    ElseIf HasWord(n, U("t\u1ed1i gi\u1ea3n"), "toi gian") Then
        t.Label = U("T\u1ed1i gi\u1ea3n")
        t.Bg = RGB(250, 251, 253): t.Bg2 = RGB(228, 233, 242)
        t.Primary = RGB(31, 56, 100): t.Accent = RGB(0, 105, 92)
        t.Good = RGB(27, 94, 32): t.Bad = RGB(183, 28, 28)
        t.Text = RGB(33, 37, 41)
        t.FontName = "Segoe UI"
        t.Rounded = False
        t.Deco = 0
    ElseIf HasWord(n, U("bi\u1ec3n"), "bien") Then
        t.Label = U("Bi\u1ec3n xanh")
        t.Bg = RGB(232, 247, 255): t.Bg2 = RGB(179, 229, 252)
        t.Primary = RGB(1, 87, 155): t.Accent = RGB(0, 105, 120)
        t.Good = RGB(0, 105, 92): t.Bad = RGB(183, 28, 28)
        t.Text = RGB(1, 45, 85)
        t.Deco = 2
    ElseIf HasWord(n, U("r\u1eebng"), "rung") Then
        t.Label = U("R\u1eebng xanh")
        t.Bg = RGB(243, 249, 236): t.Bg2 = RGB(204, 230, 178)
        t.Primary = RGB(27, 94, 32): t.Accent = RGB(130, 60, 10)
        t.Good = RGB(30, 110, 36): t.Bad = RGB(183, 28, 28)
        t.Text = RGB(20, 55, 22)
        t.Deco = 3
    ElseIf HasWord(n, U("\u0111\u00eam"), "dem") Then
        t.Label = U("\u0110\u00eam sao")
        t.Bg = RGB(16, 26, 56): t.Bg2 = RGB(44, 24, 84)
        t.Primary = RGB(255, 193, 7): t.Accent = RGB(0, 188, 212)
        t.Good = RGB(102, 187, 106): t.Bad = RGB(255, 112, 104)
        t.Text = RGB(255, 255, 255)
        t.Card = RGB(33, 47, 90)
        t.OnPrimary = RGB(25, 25, 25)
        t.Deco = 1
    ElseIf HasWord(n, U("k\u1eb9o"), "keo") Then
        t.Label = U("K\u1eb9o ng\u1ecdt")
        t.Bg = RGB(253, 236, 242): t.Bg2 = RGB(248, 200, 220)
        t.Primary = RGB(173, 20, 87): t.Accent = RGB(94, 53, 177)
        t.Good = RGB(30, 110, 36): t.Bad = RGB(183, 28, 28)
        t.Text = RGB(74, 20, 46)
        t.Deco = 2
    Else
        t.Label = U("Vui nh\u1ed9n")
        t.Flat = True
        t.Bg = RGB(255, 249, 230): t.Bg2 = RGB(255, 222, 173)
        t.Primary = RGB(191, 54, 12): t.Accent = RGB(21, 101, 192)
        t.Good = RGB(30, 110, 36): t.Bad = RGB(198, 40, 40)
        t.Text = RGB(62, 39, 35)
        t.Deco = 1
    End If
    t.Flat = True
    GetTheme = t
End Function

Private Function HasWord(ByVal n As String, ByVal vn As String, ByVal ascii As String) As Boolean
    HasWord = (InStr(1, n, Norm(vn), vbTextCompare) > 0 Or InStr(1, n, ascii, vbTextCompare) > 0)
End Function

' ---------------------------------------------------------------------------
'  Do tuong phan (WCAG): tu chon mau chu de luon doc ro
' ---------------------------------------------------------------------------
Private Function Chan(ByVal v As Long) As Double
    Dim x As Double
    x = v / 255#
    If x <= 0.03928 Then Chan = x / 12.92 Else Chan = ((x + 0.055) / 1.055) ^ 2.4
End Function

Public Function Lum(ByVal c As Long) As Double
    Lum = 0.2126 * Chan(c Mod 256) + 0.7152 * Chan((c \ 256) Mod 256) + 0.0722 * Chan((c \ 65536) Mod 256)
End Function

Public Function Contrast(ByVal a As Long, ByVal b As Long) As Double
    Dim la As Double, lb As Double
    la = Lum(a): lb = Lum(b)
    If la < lb Then Contrast = (lb + 0.05) / (la + 0.05) Else Contrast = (la + 0.05) / (lb + 0.05)
End Function

' Chon mau chu cho nen chuyen sac (bg1 -> bg2): giu mau mong muon neu du tuong phan,
' neu khong thi chon trang hoac den, mau nao ro hon
Public Function BestText(ByVal bg1 As Long, ByVal bg2 As Long, ByVal preferred As Long) As Long
    Dim cp As Double, cw As Double, cd As Double, dark As Long
    dark = RGB(28, 28, 28)
    cp = Contrast(preferred, bg1): If Contrast(preferred, bg2) < cp Then cp = Contrast(preferred, bg2)
    If cp >= 4.5 Then BestText = preferred: Exit Function
    cw = Contrast(RGB(255, 255, 255), bg1): If Contrast(RGB(255, 255, 255), bg2) < cw Then cw = Contrast(RGB(255, 255, 255), bg2)
    cd = Contrast(dark, bg1): If Contrast(dark, bg2) < cd Then cd = Contrast(dark, bg2)
    If cw >= cd Then BestText = RGB(255, 255, 255) Else BestText = dark
End Function

Public Function GradTop(ByVal c As Long) As Long
    If gFlatFill Then GradTop = c: Exit Function
    GradTop = Lighten(c, 0.12)
End Function

Public Function GradBottom(ByVal c As Long) As Long
    If gFlatFill Then GradBottom = c: Exit Function
    GradBottom = Darken(c, 0.12)
End Function

' ---------------------------------------------------------------------------
'  Mau sac
' ---------------------------------------------------------------------------
Public Function Mix(ByVal c1 As Long, ByVal c2 As Long, ByVal f As Single) As Long
    Dim r1 As Long, g1 As Long, b1 As Long, r2 As Long, g2 As Long, b2 As Long
    r1 = c1 Mod 256: g1 = (c1 \ 256) Mod 256: b1 = (c1 \ 65536) Mod 256
    r2 = c2 Mod 256: g2 = (c2 \ 256) Mod 256: b2 = (c2 \ 65536) Mod 256
    Mix = RGB(r1 + (r2 - r1) * f, g1 + (g2 - g1) * f, b1 + (b2 - b1) * f)
End Function

Public Function Lighten(ByVal c As Long, ByVal f As Single) As Long
    Lighten = Mix(c, RGB(255, 255, 255), f)
End Function

Public Function Darken(ByVal c As Long, ByVal f As Single) As Long
    Darken = Mix(c, RGB(0, 0, 0), f)
End Function

' To mau chuyen sac tu tren xuong (sang -> dam)
Public Sub Paint(ByVal shp As Shape, ByVal color As Long)
    If gFlatFill Then
        shp.Fill.Visible = msoTrue
        shp.Fill.Solid
        shp.Fill.ForeColor.RGB = color
        Exit Sub
    End If
    With shp.Fill
        .Visible = msoTrue
        .ForeColor.RGB = GradTop(color)
        .BackColor.RGB = GradBottom(color)
        .TwoColorGradient msoGradientHorizontal, 1
    End With
End Sub

' Bong do mem phia duoi
Public Sub SoftShadow(ByVal shp As Shape, Optional ByVal strength As Single = 0.6)
    On Error Resume Next
    With shp.Shadow
        .Visible = msoTrue
        .ForeColor.RGB = RGB(0, 0, 0)
        .OffsetX = 0
        .OffsetY = 2 * SH / 540
        .Blur = 10 * SH / 540
        ' Bong rat nhe: chi tach the khoi nen, khong lam nang hinh
        .Transparency = 0.82 + (strength - 0.6) * 0.3
    End With
End Sub

Public Sub ReadSlideSize()
    SW = ActivePresentation.PageSetup.SlideWidth
    SH = ActivePresentation.PageSetup.SlideHeight
End Sub

' Co chu theo chieu cao slide (thiet ke goc cao 540 diem)
Public Function FS(ByVal pt As Single) As Single
    If gFontBoost <= 0 Then gFontBoost = 1
    FS = pt * SH / 540 * gFontBoost
End Function

' Uoc luong co chu de doan van vua khung
Public Function FitFont(ByVal text As String, ByVal w As Single, ByVal h As Single, ByVal maxSize As Single, Optional ByVal minSize As Single = 10) As Single
    ' Ban 1.3: chon co chu theo bac (100%, 85%, 72%, 60%, 50%, 42%, 35% cua co toi da)
    ' thay vi giam tung diem, de cac o cung vai tro co cung co chu
    Dim steps As Variant, k As Long, size As Single
    If InStr(1, text, "[") > 0 Then text = ImgCaption(text)
    steps = Array(1, 0.85, 0.72, 0.6, 0.5, 0.42, 0.35)
    For k = 0 To UBound(steps)
        size = maxSize * steps(k)
        If size < minSize Then Exit For
        If TextFits(text, w, h, size) Then FitFont = size: Exit Function
    Next k
    FitFont = minSize
End Function

Private Function TextFits(ByVal text As String, ByVal w As Single, ByVal h As Single, ByVal size As Single) As Boolean
    Dim cpl As Single, lines As Long, para As Variant, p As Variant
    cpl = (w * 0.92) / (size * 0.52)
    If cpl < 1 Then cpl = 1
    para = Split(text, Chr(13))
    For Each p In para
        lines = lines + Int((Len(p) - 1) / cpl) + 1
    Next p
    TextFits = (lines * size * 1.3 <= h * 0.9)
End Function

' ---------------------------------------------------------------------------
'  Slide va hinh
' ---------------------------------------------------------------------------
Public Function NewBlankSlide(ByVal idx As Long) As Slide
    Dim s As Slide
    Set s = ActivePresentation.Slides.Add(idx, ppLayoutBlank)
    Dim i As Long
    For i = s.Shapes.Count To 1 Step -1
        If s.Shapes(i).Type = msoPlaceholder Then s.Shapes(i).Delete
    Next i
    Set NewBlankSlide = s
End Function

Public Sub SetBg(ByVal s As Slide, ByVal color As Long)
    s.FollowMasterBackground = msoFalse
    s.Background.Fill.Solid
    s.Background.Fill.ForeColor.RGB = color
End Sub

' Nen chuyen mau + hoa tiet trang tri (dat duoi cung, khong chan cac nut)
' Nen mot mau + hoa tiet trang tri chi o le va goc slide (khong nam sau noi dung)
Public Sub DecorateSlide(ByVal s As Slide, ByRef th As ThemeT)
    Dim i As Long, d As Shape, xs As Variant, ys As Variant, rs As Variant, cs As Variant
    gFlatFill = th.Flat
    s.FollowMasterBackground = msoFalse
    s.Background.Fill.Solid
    s.Background.Fill.ForeColor.RGB = th.Bg
    ' Anh nen cua giao vien (ban 2.1): bo hinh trang tri
    If ApplyBgImage(s) Then Exit Sub
    ' Tam hinh nam sat mep (mot phan ra ngoai slide)
    xs = Array(-0.01, 1.01, 0.99, 0.01, 0.5)
    ys = Array(0.97, 0.18, 0.99, 0.2, 1.03)
    rs = Array(0.1, 0.07, 0.12, 0.05, 0.06)
    cs = Array(th.Primary, th.Accent, th.Good, th.Accent, th.Primary)
    Select Case th.Deco
        Case 0
            Set d = s.Shapes.AddShape(msoShapeRectangle, 0, SH * 0.992, SW, SH * 0.008)
            d.Fill.Solid: d.Fill.ForeColor.RGB = th.Accent: d.Line.Visible = msoFalse
            d.Name = "CLG_Deco_0"
        Case Else
            For i = 0 To UBound(xs)
                If th.Deco = 1 And i = 1 Then
                    Set d = s.Shapes.AddShape(msoShape5pointStar, SW * xs(i) - SH * rs(i), SH * ys(i) - SH * rs(i), SH * rs(i) * 2, SH * rs(i) * 2)
                    d.Rotation = 15
                ElseIf th.Deco = 3 Then
                    Set d = s.Shapes.AddShape(msoShapeTear, SW * xs(i) - SH * rs(i), SH * ys(i) - SH * rs(i), SH * rs(i) * 2, SH * rs(i) * 2.6)
                    d.Rotation = 35 + 40 * i
                Else
                    Set d = s.Shapes.AddShape(msoShapeOval, SW * xs(i) - SH * rs(i), SH * ys(i) - SH * rs(i), SH * rs(i) * 2, SH * rs(i) * 2)
                End If
                d.Fill.Solid
                d.Fill.ForeColor.RGB = cs(i)
                d.Fill.Transparency = 0.8
                d.Line.Visible = msoFalse
                d.Name = "CLG_Deco_" & i
            Next i
    End Select
End Sub

Public Sub StyleText(ByVal shp As Shape, ByVal text As String, ByVal size As Single, ByVal color As Long, ByRef th As ThemeT, Optional ByVal bold As Boolean = False, Optional ByVal align As Long = 2)
    Dim hasImg As Boolean, s2 As Single
    ' Ma hinh "[Hinh n]": to anh len hop, chu kem theo (neu co) nam o day hop
    If InStr(1, text, "[") > 0 Then hasImg = ImgApply(shp, text)
    If hasImg And Len(text) > 0 Then
        s2 = FitFont(text, shp.Width, shp.Height * 0.3, size, 8)
        If s2 < size Then size = s2
    End If
    With shp.TextFrame
        .WordWrap = msoTrue
        .AutoSize = ppAutoSizeNone
        .VerticalAnchor = IIf(hasImg, msoAnchorBottom, msoAnchorMiddle)
        .MarginLeft = 4: .MarginRight = 4: .MarginTop = 2: .MarginBottom = 2
        With .TextRange
            .Text = text
            .ParagraphFormat.Alignment = align
            .Font.Name = th.FontName
            .Font.Size = size
            .Font.Color.RGB = color
            .Font.Bold = IIf(bold, msoTrue, msoFalse)
        End With
    End With
End Sub

' Hop co nen (nut, the, o)
Public Function AddBox(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                       ByVal fillColor As Long, ByVal text As String, ByVal size As Single, ByVal textColor As Long, _
                       ByRef th As ThemeT, Optional ByVal bold As Boolean = True, Optional ByVal shapeType As Long = -1, _
                       Optional ByVal lineColor As Long = -1) As Shape
    Dim shp As Shape, st As Long
    If shapeType = -1 Then
        st = IIf(th.Rounded, msoShapeRoundedRectangle, msoShapeRectangle)
    Else
        st = shapeType
    End If
    Set shp = s.Shapes.AddShape(st, x, y, w, h)
    If fillColor = th.Card Or fillColor = RGB(255, 255, 255) Then
        shp.Fill.Solid
        shp.Fill.ForeColor.RGB = fillColor
    Else
        Paint shp, fillColor
    End If
    ' Ban 1.3: o mau khong vien; the co vien mong 1,5 pt
    If lineColor = -1 Then
        shp.Line.Visible = msoFalse
    Else
        shp.Line.Visible = msoTrue
        shp.Line.ForeColor.RGB = lineColor
        shp.Line.Weight = 1.5
    End If
    ' Bo goc co dinh khoang 12 pt, khong phu thuoc kich thuoc hop
    If th.Rounded And st = msoShapeRoundedRectangle Then
        If w < h Then shp.Adjustments(1) = (12 * SH / 540) / w Else shp.Adjustments(1) = (12 * SH / 540) / h
        If shp.Adjustments(1) > 0.5 Then shp.Adjustments(1) = 0.5
    End If
    SoftShadow shp
    If fillColor = th.Card Or fillColor = RGB(255, 255, 255) Then
        textColor = BestText(fillColor, fillColor, textColor)
    Else
        textColor = BestText(GradTop(fillColor), GradBottom(fillColor), textColor)
    End If
    StyleText shp, text, size, textColor, th, bold, ppAlignCenter
    Set AddBox = shp
End Function

' Chu khong nen
Public Function AddLabel(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                         ByVal text As String, ByVal size As Single, ByVal color As Long, ByRef th As ThemeT, _
                         Optional ByVal bold As Boolean = False, Optional ByVal align As Long = 2) As Shape
    Dim shp As Shape
    Set shp = s.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, w, h)
    StyleText shp, text, size, BestText(th.Bg, th.Bg2, color), th, bold, align
    ' Textbox tu thu nho khi vua tao: dat lai kich thuoc de chu canh giua theo chieu doc
    shp.Top = y: shp.Height = h
    Set AddLabel = shp
End Function

' Ban 1.5 (dot B): mau co dinh cho phuong an A, B, C, D kem hinh ky hieu
Public Function OptColor(ByVal k As Long) As Long
    Select Case k
        Case 1: OptColor = RGB(211, 47, 47)
        Case 2: OptColor = RGB(25, 118, 210)
        Case 3: OptColor = RGB(230, 110, 0)
        Case Else: OptColor = RGB(46, 125, 50)
    End Select
End Function

Public Function OptSymbol(ByVal k As Long) As String
    Select Case k
        Case 1: OptSymbol = ChrW(9650)
        Case 2: OptSymbol = ChrW(9670)
        Case 3: OptSymbol = ChrW(9679)
        Case Else: OptSymbol = ChrW(9632)
    End Select
End Function

' Doc "i/n" o cuoi phu de (Cau 3/10, Tram 2/5...): tra ve False neu khong co
Private Function ParseProgress(ByVal t As String, ByRef i As Long, ByRef n As Long) As Boolean
    Dim p As Long, a As Long, b As Long
    p = InStrRev(t, "/")
    If p < 2 Then Exit Function
    a = p - 1
    Do While a >= 1
        If Not Mid$(t, a, 1) Like "#" Then Exit Do
        a = a - 1
    Loop
    b = p + 1
    Do While b <= Len(t)
        If Not Mid$(t, b, 1) Like "#" Then Exit Do
        b = b + 1
    Loop
    If a = p - 1 Or b = p + 1 Or (p - 1 - a) > 3 Or (b - p - 1) > 3 Then Exit Function
    i = CLng(Mid$(t, a + 1, p - 1 - a))
    n = CLng(Mid$(t, p + 1, b - p - 1))
    ParseProgress = (n > 1 And i >= 1 And i <= n)
End Function

' Thanh tieu de phia tren slide
Public Sub AddTitleBar(ByVal s As Slide, ByVal title As String, ByRef th As ThemeT, Optional ByVal subtitle As String = "")
    Dim bar As Shape, stripe As Shape, sub1 As Shape, fill1 As Shape, pi As Long, pn As Long
    Set bar = s.Shapes.AddShape(msoShapeRectangle, 0, 0, SW, SH * 0.115)
    Paint bar, th.Primary
    bar.Line.Visible = msoFalse
    SoftShadow bar, 0.55
    ' Ban 1.3: tieu de can trai theo le 5%, chu vua phai; vach mau nhan mong
    StyleText bar, title, FitFont(title, SW * 0.7, SH * 0.115, FS(26), 14), BestText(th.Primary, th.Primary, th.OnPrimary), th, True, ppAlignLeft
    bar.TextFrame.MarginLeft = SW * 0.05
    bar.Name = "CLG_TitleBar"
    Set stripe = s.Shapes.AddShape(msoShapeRectangle, 0, SH * 0.115, SW, SH * 0.006)
    stripe.Fill.Solid: stripe.Fill.ForeColor.RGB = th.Accent: stripe.Line.Visible = msoFalse
    stripe.Name = "CLG_TitleStripe"
    ' Ban 1.5: phu de dang "Cau 3/10" -> vach mau thanh thanh tien do
    If ParseProgress(subtitle, pi, pn) Then
        s.Tags.Add "CLG_Q", "1"
        stripe.Top = SH * 0.115: stripe.Height = SH * 0.012
        stripe.Fill.ForeColor.RGB = Mix(th.Primary, RGB(255, 255, 255), 0.72)
        Set fill1 = s.Shapes.AddShape(msoShapeRectangle, 0, SH * 0.115, SW * pi / pn, SH * 0.012)
        fill1.Fill.Solid: fill1.Fill.ForeColor.RGB = th.Accent: fill1.Line.Visible = msoFalse
        fill1.Name = "CLG_Progress"
    End If
    If Len(subtitle) > 0 Then
        Set sub1 = AddBox(s, SW * 0.79, SH * 0.025, SW * 0.16, SH * 0.065, RGB(255, 255, 255), subtitle, FS(16), th.Primary, th, True, msoShapeRoundedRectangle)
        sub1.Adjustments(1) = 0.5
        sub1.Shadow.Visible = msoFalse
        sub1.Name = "CLG_SubTitle"
    End If
End Sub

' ---------------------------------------------------------------------------
'  Hanh dong khi bam
' ---------------------------------------------------------------------------
Public Sub LinkToSlide(ByVal shp As Shape, ByVal target As Slide)
    Dim i As Long
    ' Nhom hinh khong nhan thiet dat hanh dong: gan cho tung hinh ben trong
    If shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            LinkToSlide shp.GroupItems(i), target
        Next i
        Exit Sub
    End If
    With shp.ActionSettings(ppMouseClick)
        .Action = ppActionHyperlink
        .Hyperlink.Address = ""
        .Hyperlink.SubAddress = target.SlideID & "," & target.SlideIndex & "," & "Slide " & target.SlideIndex
    End With
End Sub

Public Sub LinkNext(ByVal shp As Shape)
    Dim i As Long
    If shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            LinkNext shp.GroupItems(i)
        Next i
        Exit Sub
    End If
    shp.ActionSettings(ppMouseClick).Action = ppActionNextSlide
End Sub

' Ban 3.4: gan macro cho nut BAT DAU cua slide gioi thieu. Chi tim nut theo ten
' (nhan vat ve tay, bong bong... la nhom/duong ke, khong doc duoc ActionSettings)
Public Sub LinkStart(ByVal intro As Slide, ByVal macroName As String)
    Dim shp As Shape, i As Long
    On Error Resume Next
    Set shp = intro.Shapes("CLG_Start")
    On Error GoTo 0
    If Not shp Is Nothing Then
        LinkMacro shp, macroName
        Exit Sub
    End If
    On Error Resume Next
    For i = 1 To intro.Shapes.Count
        Set shp = intro.Shapes(i)
        If shp.Type = msoAutoShape Then
            If shp.ActionSettings(ppMouseClick).Action = ppActionNextSlide Then LinkMacro shp, macroName
        End If
    Next i
    On Error GoTo 0
End Sub

Public Sub LinkMacro(ByVal shp As Shape, ByVal macroName As String)
    Dim i As Long
    If shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            LinkMacro shp.GroupItems(i), macroName
        Next i
        Exit Sub
    End If
    With shp.ActionSettings(ppMouseClick)
        .Action = ppActionRunMacro
        .Run = macroName
    End With
End Sub

' ---------------------------------------------------------------------------
'  Ban 1.5: o tren bang chon (Hop qua, Hai qua, Bang o diem). Khi bat danh dau
'  (gTileMark), bam o chay macro: hien lop mo + dau tich roi sang slide cau hoi
' ---------------------------------------------------------------------------
Private Sub TagTile(ByVal shp As Shape, ByVal i As Long, ByVal target As Slide)
    Dim k As Long
    shp.Tags.Add "CLG_TILE", CStr(i)
    shp.Tags.Add "CLG_GOTO", CStr(target.SlideID)
    If shp.Type = msoGroup Then
        For k = 1 To shp.GroupItems.Count
            shp.GroupItems(k).Tags.Add "CLG_TILE", CStr(i)
            shp.GroupItems(k).Tags.Add "CLG_GOTO", CStr(target.SlideID)
        Next k
    End If
End Sub

Public Sub LinkTile(ByVal board As Slide, ByVal tile As Shape, ByVal i As Long, ByVal target As Slide)
    Dim ov As Shape, badge As Shape, grp As Shape, d As Single
    If Not gTileMark Then
        LinkToSlide tile, target
        Exit Sub
    End If
    TagTile tile, i, target
    target.Tags.Add "CLG_TILEQ", CStr(i)
    LinkMacro tile, "CLG_MoO"
    Set ov = board.Shapes.AddShape(msoShapeRoundedRectangle, tile.Left, tile.Top, tile.Width, tile.Height)
    ov.Fill.Solid
    ov.Fill.ForeColor.RGB = RGB(255, 255, 255)
    ov.Fill.Transparency = 0.35
    ov.Line.Visible = msoFalse
    ov.Name = "CLG_DoneOv" & i
    d = tile.Height * 0.4
    If d > tile.Width * 0.4 Then d = tile.Width * 0.4
    If d > SH * 0.08 Then d = SH * 0.08
    Set badge = board.Shapes.AddShape(msoShapeOval, tile.Left + tile.Width - d * 1.05, tile.Top + d * 0.05, d, d)
    badge.Fill.Solid
    badge.Fill.ForeColor.RGB = RGB(46, 125, 50)
    badge.Line.ForeColor.RGB = RGB(255, 255, 255)
    badge.Line.Weight = 2
    With badge.TextFrame
        .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
        .WordWrap = msoFalse
        .TextRange.Text = ChrW(10004)
        .TextRange.ParagraphFormat.Alignment = ppAlignCenter
        .TextRange.Font.Size = d * 0.55
        .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Color.RGB = RGB(255, 255, 255)
    End With
    badge.Name = "CLG_DoneBadge" & i
    Set grp = board.Shapes.Range(Array(ov.Name, badge.Name)).Group
    grp.Name = "CLG_DONE_" & i
    grp.Visible = msoFalse
End Sub

' Bo dem "Con N o" o goc phai thanh tieu de va nut Dat lai (chi khi bat danh dau)
Public Sub AddTileCounter(ByVal board As Slide, ByVal n As Long, ByRef th As ThemeT)
    Dim b As Shape, t As String
    If Not gTileMark Then Exit Sub
    t = TX(U("C\u00f2n # \u00f4"), U("# left"))
    board.Tags.Add "CLG_TXT_LEFT", t
    Set b = AddBox(board, SW * 0.79, SH * 0.025, SW * 0.16, SH * 0.065, RGB(255, 255, 255), Replace(t, "#", CStr(n)), FS(16), th.Primary, th, True, msoShapeRoundedRectangle)
    b.Adjustments(1) = 0.5
    b.Shadow.Visible = msoFalse
    b.Name = "CLG_LEFT"
    Set b = AddBox(board, SW * 0.02, SH * 0.88, SW * 0.16, SH * 0.09, th.Card, TX(U("\u0110\u1eb7t l\u1ea1i"), U("Reset")), FS(18), th.Primary, th)
    b.Name = "CLG_MoLai"
    LinkMacro b, "CLG_MoLai"
End Sub

' Nut "Tiep" o goc duoi phai
Public Function AddNextButton(ByVal s As Slide, ByRef th As ThemeT, Optional ByVal caption As String = "") As Shape
    Dim b As Shape
    If Len(caption) = 0 Then caption = TX(U("Ti\u1ebfp  \u25ba"), U("Next \u25ba"))
    Set b = AddBox(s, SW * 0.82, SH * 0.88, SW * 0.16, SH * 0.09, th.Accent, caption, FS(18), th.OnPrimary, th)
    b.Name = "CLG_Next"
    LinkNext b
    Set AddNextButton = b
End Function

' ---------------------------------------------------------------------------
'  Hieu ung kich hoat (trigger) - khong can macro
' ---------------------------------------------------------------------------
Public Function NewSeq(ByVal s As Slide) As Sequence
    Set NewSeq = s.TimeLine.InteractiveSequences.Add()
End Function

' Them mot "lan bam" moi tren nut trig: target hien ra (hoac bien mat neu isExit)
Public Function TrigClick(ByVal seq As Sequence, ByVal trig As Shape, ByVal target As Shape, Optional ByVal isExit As Boolean = False, Optional ByVal effectId As Long = -1) As Effect
    Dim eff As Effect
    If effectId = -1 Then effectId = msoAnimEffectFade
    Set eff = seq.AddEffect(Shape:=target, effectId:=effectId, trigger:=msoAnimTriggerOnShapeClick)
    With eff.Timing
        .TriggerType = msoAnimTriggerOnShapeClick
        .TriggerShape = trig
        .Duration = 0.3
    End With
    If isExit Then eff.Exit = msoTrue
    Set TrigClick = eff
End Function

' Hieu ung chay cung luc voi hieu ung truoc trong cung lan bam
Public Function TrigWith(ByVal seq As Sequence, ByVal target As Shape, Optional ByVal isExit As Boolean = False, Optional ByVal effectId As Long = -1) As Effect
    Dim eff As Effect
    If effectId = -1 Then effectId = msoAnimEffectFade
    Set eff = seq.AddEffect(Shape:=target, effectId:=effectId, trigger:=msoAnimTriggerWithPrevious)
    eff.Timing.Duration = 0.3
    If isExit Then eff.Exit = msoTrue
    Set TrigWith = eff
End Function

' Ban 3.5: nhun nhay (len xuong 3 lan) sau hieu ung truoc trong cung lan bam
Public Sub TrigHop(ByVal seq As Sequence, ByVal target As Shape)
    Dim eff As Effect, bh As AnimationBehavior
    On Error Resume Next
    Set eff = seq.AddEffect(Shape:=target, effectId:=msoAnimEffectCustom, trigger:=msoAnimTriggerAfterPrevious)
    If eff Is Nothing Then Exit Sub
    Set bh = eff.Behaviors.Add(msoAnimTypeMotion)
    bh.MotionEffect.Path = "M 0 0 L 0 -0.035 E"
    With eff.Timing
        .Duration = 0.22
        .AutoReverse = msoTrue
        .RepeatCount = 3
    End With
End Sub

' Hieu ung chay sau hieu ung truoc, co do tre (giay)
Public Function TrigAfter(ByVal seq As Sequence, ByVal target As Shape, ByVal delaySec As Single, Optional ByVal isExit As Boolean = False) As Effect
    Dim eff As Effect
    Set eff = seq.AddEffect(Shape:=target, effectId:=msoAnimEffectFade, trigger:=msoAnimTriggerAfterPrevious)
    eff.Timing.Duration = 0.3
    eff.Timing.TriggerDelayTime = delaySec
    If isExit Then eff.Exit = msoTrue
    Set TrigAfter = eff
End Function

' ---------------------------------------------------------------------------
'  Tuan tu hoa du lieu bang (luu vao Tags)
' ---------------------------------------------------------------------------
Public Function RowSep() As String
    RowSep = ChrW(&H241E)
End Function

Public Function CellSep() As String
    CellSep = ChrW(&H241F)
End Function

Public Function Serialize(ByVal rows As Collection) As String
    Dim r As Variant, out As String, first As Boolean
    first = True
    For Each r In rows
        If Not first Then out = out & RowSep()
        out = out & Join(r, CellSep())
        first = False
    Next r
    Serialize = out
End Function

Public Function Deserialize(ByVal s As String) As Collection
    Dim c As New Collection, parts As Variant, i As Long
    If Len(s) > 0 Then
        parts = Split(s, RowSep())
        For i = LBound(parts) To UBound(parts)
            c.Add Split(parts(i), CellSep())
        Next i
    End If
    Set Deserialize = c
End Function

' Lay o thu col (0-based) cua mot dong, tra ve "" neu khong co
Public Function CellAt(ByVal row As Variant, ByVal col As Long) As String
    If col <= UBound(row) Then CellAt = CleanText(CStr(row(col))) Else CellAt = ""
End Function

' ---------------------------------------------------------------------------
'  Ngau nhien
' ---------------------------------------------------------------------------
Public Sub ShuffleLongs(ByRef arr() As Long)
    Dim i As Long, j As Long, tmp As Long
    Randomize
    For i = UBound(arr) To LBound(arr) + 1 Step -1
        j = LBound(arr) + Int(Rnd() * (i - LBound(arr) + 1))
        tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
    Next i
End Sub

Public Function NewGameId() As String
    Randomize
    NewGameId = Format$(Now, "yymmddhhnnss") & CStr(Int(Rnd() * 9000) + 1000)
End Function
