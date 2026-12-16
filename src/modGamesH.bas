Attribute VB_Name = "modGamesH"
' ===========================================================================
'  Tro choi lop hoc - Ban 3.x: tro moi
'   41. Lat cap tim hinh (kieu Truc xanh): lat hai o, trung cap thi o bien
'       mat va lo dan anh bi an; cac doi thi dua, cuoi cung doan tu khoa.
'       Cach choi 1: giao vien tu lat (hieu ung, khong macro)
'       Cach choi 2: tu dong cham (macro CLG_LatCap... trong CLG_Runtime)
' ===========================================================================
Option Explicit

' Tuy chon cua Lat cap: 2 tu khoa, 3 so doi, 4 diem moi cap, 5 diem tu khoa, 6 cach choi
Public Function LatCapAuto(ByVal g As String, ByVal opts As Variant) As Boolean
    Dim n As String
    If g <> "LATCAP" Then Exit Function
    If Not IsArray(opts) Then Exit Function
    If UBound(opts) < 6 Then Exit Function
    n = Norm(CStr(opts(6)))
    LatCapAuto = (InStr(1, n, Norm(U("tự động")), vbBinaryCompare) > 0 Or InStr(1, n, "tu dong", vbBinaryCompare) > 0)
End Function

' So cot cua luoi c o sao cho o gan voi ti le 4:3 nhat (c chia het cho so cot)
Private Function GridCols(ByVal c As Long, ByVal aw As Single, ByVal ah As Single) As Long
    Dim k As Long, best As Long, bestD As Double, d As Double, cw As Double, chh As Double
    best = c: bestD = 1E+30
    For k = 2 To c
        If c Mod k = 0 Then
            cw = aw / k: chh = ah / (c / k)
            d = Abs(Log(cw / chh) - Log(1.3))
            If d < bestD Then bestD = d: best = k
        End If
    Next k
    GridCols = best
End Function

Public Function GenLatCap(ByVal inS As Slide, ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, c As Long, cols As Long, nr As Long, p As Long, t As Long
    Dim texts() As String, pairOf() As Long, order() As Long
    Dim s As Slide, img As Shape, pic As Shape, face As Shape, back As Shape, flip As Shape, cover2 As Shape
    Dim b As Shape, msg As Shape, seq As Sequence, intro As Slide
    Dim ax As Single, ay As Single, aw As Single, ah As Single, cw As Single, ch As Single, x As Single, y As Single, fs1 As Single
    Dim keyTxt As String, teams As Long, ptsPair As Long, ptsKey As Long, auto As Boolean, names As String, txt As String

    n = rows.Count
    c = n * 2
    ReDim texts(1 To c): ReDim pairOf(1 To c): ReDim order(1 To c)
    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenLatCap = U("Dòng ") & i & U(": chưa có thẻ thứ nhất."): Exit Function
        texts(2 * i - 1) = CellAt(r, 0): pairOf(2 * i - 1) = i
        texts(2 * i) = CellAt(r, 1): pairOf(2 * i) = i
        If Len(texts(2 * i)) = 0 Then texts(2 * i) = texts(2 * i - 1)
    Next r
    keyTxt = Trim$(CStr(opts(2)))
    teams = CLng(Val(CStr(opts(3))))
    If teams < 1 Or teams > 4 Then GenLatCap = U("Tùy chọn Số đội phải từ 1 đến 4."): Exit Function
    ptsPair = CLng(Val(CStr(opts(4))))
    If ptsPair <= 0 Then ptsPair = 10
    ptsKey = CLng(Val(CStr(opts(5))))
    If ptsKey <= 0 Then ptsKey = 30
    auto = LatCapAuto("LATCAP", opts)
    For i = 1 To c
        order(i) = i
    Next i
    ShuffleLongs order

    If auto Then
        txt = TX(U("Mỗi lượt, đội chơi gọi hai số. Hai ô là một cặp thì ô biến mất, lộ ra một phần bức ảnh bí ẩn và đội được cộng điểm." & vbCr & _
                   "Không phải cặp thì ô tự úp lại, lượt chuyển sang đội khác." & vbCr & _
                   "Đoán được từ khóa của bức ảnh thì bấm TỪ KHÓA, đoán đúng được điểm thưởng."), _
                 U("Each turn, a team calls two numbers. If the two tiles match, they disappear, part of the mystery picture shows and the team scores." & vbCr & _
                   "If they do not match, the tiles flip back and the next team plays." & vbCr & _
                   "Know the keyword of the picture? Click KEYWORD; a right guess wins bonus points."))
    Else
        txt = TX(U("Mỗi lượt, đội chơi gọi hai số. Giáo viên bấm vào số để lật ô." & vbCr & _
                   "Hai ô là một cặp: bấm vào từng ô để ô biến mất, lộ ra một phần bức ảnh bí ẩn." & vbCr & _
                   "Không phải cặp: bấm nút ↺ ở góc ô để úp lại." & vbCr & _
                   "Đoán được từ khóa thì bấm TỪ KHÓA."), _
                 U("Each turn, a team calls two numbers. The teacher clicks the numbers to flip the tiles." & vbCr & _
                   "If they match, click each tile to remove it and show part of the mystery picture." & vbCr & _
                   "If they do not match, click the ↺ button in the corner to flip it back." & vbCr & _
                   "Know the keyword? Click KEYWORD."))
    End If
    AddIntroSlide title, txt, th
    If auto Then
        ' Nut BAT DAU: dat lai bang (diem, o da mo) roi vao choi
        Set intro = ActivePresentation.Slides(gAt - 1)
        LinkStart intro, "CLG_LatCapBatDau"
    End If

    Set s = NewGameSlide(th)
    AddTitleBar s, title, th, TX(U("Tìm "), U("Find ")) & n & TX(U(" cặp"), U(" pairs"))
    ax = SW * 0.03: ay = SH * 0.15: aw = SW * 0.68: ah = SH * 0.82

    ' Anh bi an (hoac o chu tu khoa) nam duoi luoi o
    Set pic = FindPicture(inS)
    If Not pic Is Nothing Then
        pic.Copy
        Set img = s.Shapes.Paste.Item(1)
        img.LockAspectRatio = msoTrue
        img.Width = aw
        If img.Height > ah Then img.Height = ah
        img.Left = ax + (aw - img.Width) / 2
        img.Top = ay + (ah - img.Height) / 2
    Else
        If Len(keyTxt) > 0 Then txt = keyTxt Else txt = TX(U("Giỏi lắm!"), U("Well done!"))
        Set img = AddBox(s, ax, ay, aw, ah, th.Card, txt, FitFont(txt, aw * 0.9, ah * 0.9, FS(72), 20), th.Primary, th, True, -1, th.Primary)
    End If
    img.Name = "CLG_Picture"

    cols = GridCols(c, img.Width, img.Height)
    nr = c \ cols
    cw = img.Width / cols: ch = img.Height / nr
    fs1 = IIf(cw < ch, cw, ch) * 0.42
    If fs1 > FS(44) Then fs1 = FS(44)
    For i = 1 To c
        p = order(i)
        x = img.Left + ((i - 1) Mod cols) * cw
        y = img.Top + Int((i - 1) / cols) * ch
        Set face = AddBox(s, x, y, cw, ch, th.Card, texts(p), FitFont(texts(p), cw * 0.86, ch * 0.86, FS(28), 9), th.Text, th, True, msoShapeRectangle, th.Primary)
        face.Line.Weight = 2.5
        face.Shadow.Visible = msoFalse
        face.Name = "CLG_Face" & i
        face.Tags.Add "CLG_PAIR", CStr(pairOf(p))
        If Not auto Then
            Set flip = AddBox(s, x + cw - IIf(cw < ch, cw, ch) * 0.26, y + 2, IIf(cw < ch, cw, ch) * 0.24, IIf(cw < ch, cw, ch) * 0.24, th.Accent, U("↺"), IIf(cw < ch, cw, ch) * 0.15, th.OnPrimary, th, True, msoShapeOval)
            flip.Shadow.Visible = msoFalse
            flip.TextFrame.MarginLeft = 0: flip.TextFrame.MarginRight = 0
            flip.TextFrame.MarginTop = 0: flip.TextFrame.MarginBottom = 0
            flip.Name = "CLG_Flip" & i
            Set cover2 = AddBox(s, x, y, cw, ch, Palette(i - 1), CStr(i), fs1, RGB(255, 255, 255), th, True, msoShapeRectangle, RGB(255, 255, 255))
            cover2.Line.Weight = 3
            cover2.Shadow.Visible = msoFalse
            cover2.Name = "CLG_BackAgain" & i
        End If
        Set back = AddBox(s, x, y, cw, ch, Palette(i - 1), CStr(i), fs1, RGB(255, 255, 255), th, True, msoShapeRectangle, RGB(255, 255, 255))
        back.Line.Weight = 3
        back.Shadow.Visible = msoFalse
        back.Name = "CLG_Back" & i
        back.Tags.Add "CLG_IDX", CStr(i)
        If auto Then
            face.Visible = msoFalse
            LinkMacro back, "CLG_LatCap"
        Else
            ' Bam so -> lat o; bam mat o -> o bien mat (trung cap);
            ' bam nut xoay -> up lai; bam o up lai -> lat lan nua
            Set seq = NewSeq(s)
            TrigClick seq, back, back, True
            Set seq = NewSeq(s)
            TrigClick seq, face, face, True
            TrigWith seq, flip, True
            Set seq = NewSeq(s)
            TrigClick seq, flip, cover2
            Set seq = NewSeq(s)
            TrigClick seq, cover2, cover2, True
        End If
    Next i

    ' Bang ben phai
    If auto Then
        Set b = AddBox(s, SW * 0.74, SH * 0.15, SW * 0.23, SH * 0.08, th.Card, "", FS(18), th.Text, th, True, -1, th.Primary)
        b.Name = "CLG_Turn"
        LinkMacro b, "CLG_LatCapLuot"
        For t = 1 To teams
            If t > 1 Then names = names & CellSep()
            names = names & TX(U("Đội "), U("Team ")) & t
            Set b = AddBox(s, SW * 0.74, SH * 0.25 + (t - 1) * SH * 0.075, SW * 0.23, SH * 0.065, TeamColor(t - 1), TX(U("Đội "), U("Team ")) & t & ": 0", FS(18), RGB(255, 255, 255), th)
            b.Name = "CLG_TScore" & t
            b.Tags.Add "CLG_TEAM", CStr(t)
            LinkMacro b, "CLG_LatCapThuong"
            s.Tags.Add "CLG_S_" & t, "0"
        Next t
        Set b = AddBox(s, SW * 0.74, SH * 0.57, SW * 0.23, SH * 0.08, th.Primary, TX(U("TỪ KHÓA"), U("KEYWORD")), FS(20), th.OnPrimary, th)
        b.Name = "CLG_KeyBtn"
        LinkMacro b, "CLG_LatCapKhoa"
        Set msg = AddBox(s, SW * 0.74, SH * 0.665, SW * 0.23, SH * 0.1, RGB(255, 193, 7), "", FS(18), th.Text, th)
        msg.Name = "CLG_Msg"
        msg.Visible = msoFalse
        Set b = AddBox(s, SW * 0.74, SH * 0.785, SW * 0.23, SH * 0.07, RGB(120, 120, 120), TX(U("Chơi lại"), U("Play again")), FS(16), RGB(255, 255, 255), th)
        b.Name = "CLG_Replay"
        LinkMacro b, "CLG_LatCapLai"
        s.Tags.Add "CLG_N", CStr(c)
        s.Tags.Add "CLG_LEFT", CStr(n)
        s.Tags.Add "CLG_TEAMS", CStr(teams)
        s.Tags.Add "CLG_TURN", "1"
        s.Tags.Add "CLG_OPEN1", "0"
        s.Tags.Add "CLG_NAMES", names
        s.Tags.Add "CLG_PTS", CStr(ptsPair)
        s.Tags.Add "CLG_BONUS", CStr(ptsKey)
        s.Tags.Add "CLG_KEYTXT", keyTxt
        s.Tags.Add "CLG_TXT_TURN", TX(U("Lượt: "), U("Turn: "))
        s.Tags.Add "CLG_TXT_KEY", TX(U("Từ khóa: "), U("Keyword: "))
        s.Tags.Add "CLG_TXT_END", TX(U("Hết cặp! Dẫn đầu: "), U("All pairs found! Leader: "))
        s.Tags.Add "CLG_TXT_DONE", TX(U("Đã tìm hết các cặp!"), U("All pairs found!"))
        s.Tags.Add "CLG_TXT_TIE", TX(U("Hết cặp! Các đội hòa nhau."), U("All pairs found! It is a tie."))
        s.Shapes("CLG_Turn").TextFrame.TextRange.Text = TX(U("Lượt: "), U("Turn: ")) & TX(U("Đội "), U("Team ")) & "1"
        With s.Shapes("CLG_TScore1").Line
            .Visible = msoTrue: .ForeColor.RGB = RGB(255, 213, 79): .Weight = 4
        End With
        AddLabel s, SW * 0.74, SH * 0.865, SW * 0.08, SH * 0.1, TX(U("Bấm ô điểm: +"), U("Click score: +")) & ptsKey, FS(10), th.Text, th, False, ppAlignLeft
    Else
        txt = TX(U("Bấm số để lật ô." & vbCr & "Trùng cặp: bấm vào từng ô để ô biến mất." & vbCr & "Không trùng: bấm ↺ để úp lại."), _
                 U("Click a number to flip it." & vbCr & "A match: click each tile to remove it." & vbCr & "No match: click ↺ to flip it back."))
        Set b = AddBox(s, SW * 0.74, SH * 0.15, SW * 0.23, SH * 0.38, th.Card, txt, FitFont(txt, SW * 0.21, SH * 0.36, FS(16), 9), th.Text, th, False, -1, th.Primary)
        b.Name = "CLG_HowTo"
        Set b = AddBox(s, SW * 0.74, SH * 0.57, SW * 0.23, SH * 0.08, th.Primary, TX(U("TỪ KHÓA"), U("KEYWORD")), FS(20), th.OnPrimary, th)
        b.Name = "CLG_KeyBtn"
        txt = keyTxt
        If Len(txt) = 0 Then txt = TX(U("Cả lớp cùng đoán!"), U("Guess together!"))
        Set msg = AddBox(s, SW * 0.74, SH * 0.665, SW * 0.23, SH * 0.12, RGB(255, 193, 7), txt, FitFont(txt, SW * 0.21, SH * 0.11, FS(24), 10), th.Text, th)
        msg.Name = "CLG_Msg"
        Set seq = NewSeq(s)
        TrigClick seq, b, msg, False, msoAnimEffectZoom
    End If
    AddNextButton s, th
    AddEndSlide title, th
    GenLatCap = ""
End Function

' ===========================================================================
'  Ban 3.2: tro keo tha moi
'   42. Cho thu an   43. Ghep tranh   44. Nem bong vao ro
' ===========================================================================
Private Function PraiseBox(ByVal s As Slide, ByRef th As ThemeT) As Shape
    Dim pr As Shape
    Set pr = AddCheer(s, th, "")
    pr.Name = "CLG_Praise"
    pr.Visible = msoFalse
    Set PraiseBox = pr
End Function

' Ban 3.9: qua bong ro co gan (mot nhom: than cam, duong ngang, duong doc, hai gan cong)
Private Function DrawBasketball(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal d As Single) As Shape
    Dim body As Shape, ln As Shape, nm(0 To 4) As Variant, r As Single, cx As Single, cy As Single
    Dim k As Long, sg As Single, pts(0 To 3, 0 To 1) As Single, seam As Long, wSeam As Single
    r = d / 2: cx = x + r: cy = y + r
    seam = RGB(70, 35, 12)
    wSeam = d * 0.035
    If wSeam < 1.25 Then wSeam = 1.25
    Set body = s.Shapes.AddShape(msoShapeOval, x, y, d, d)
    Paint body, RGB(239, 108, 0)
    body.Line.Visible = msoTrue: body.Line.ForeColor.RGB = seam: body.Line.Weight = wSeam
    SoftShadow body
    body.Name = "CLG_BallBody"
    nm(0) = body.Name
    ' Duong doc va duong ngang qua tam
    Set ln = s.Shapes.AddLine(cx, y + d * 0.01, cx, y + d * 0.99)
    ln.Line.ForeColor.RGB = seam: ln.Line.Weight = wSeam
    ln.Name = "CLG_BallSeam1"
    nm(1) = ln.Name
    Set ln = s.Shapes.AddLine(x + d * 0.01, cy, x + d * 0.99, cy)
    ln.Line.ForeColor.RGB = seam: ln.Line.Weight = wSeam
    ln.Name = "CLG_BallSeam2"
    nm(2) = ln.Name
    ' Hai gan cong hai ben, cong vao phia tam
    For k = 0 To 1
        sg = IIf(k = 0, -1, 1)
        pts(0, 0) = cx + sg * r * 0.55: pts(0, 1) = cy - r * 0.83
        pts(1, 0) = cx + sg * r * 0.2: pts(1, 1) = cy - r * 0.4
        pts(2, 0) = cx + sg * r * 0.2: pts(2, 1) = cy + r * 0.4
        pts(3, 0) = cx + sg * r * 0.55: pts(3, 1) = cy + r * 0.83
        Set ln = s.Shapes.AddCurve(pts)
        ln.Fill.Visible = msoFalse
        ln.Line.ForeColor.RGB = seam: ln.Line.Weight = wSeam
        ln.Name = "CLG_BallSeam" & (3 + k)
        nm(3 + k) = ln.Name
    Next k
    Set DrawBasketball = s.Shapes.Range(nm).Group
End Function

Private Function AnswerBtn(ByVal s As Slide, ByRef th As ThemeT) As Shape
    Set AnswerBtn = AddBox(s, SW * 0.04, SH * 0.88, SW * 0.18, SH * 0.09, th.Primary, TX(U("ĐÁP ÁN"), U("ANSWER")), FS(20), th.OnPrimary, th)
    AnswerBtn.Name = "CLG_ShowAnswer"
End Function

Private Function FoodColor(ByVal k As Long) As Long
    Select Case k Mod 4
        Case 0: FoodColor = RGB(239, 108, 0)
        Case 1: FoodColor = RGB(198, 40, 40)
        Case 2: FoodColor = RGB(124, 179, 66)
        Case Else: FoodColor = RGB(141, 110, 99)
    End Select
End Function

' ---------------------------------------------------------------------------
'  42. CHO THU AN
' ---------------------------------------------------------------------------
Public Function GenChoThuAn(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, k As Long, cnt As Long, kindOpt As Long, kind As Long, mode As String
    Dim s As Slide, ani As Shape, zone As Shape, food As Shape, pr As Shape, b As Shape
    Dim words(0 To 3) As String, order() As Long, h As Single, ax As Single, yFeet As Single, hz As Single
    Dim fw As Single, fh As Single, x As Single, y As Single, txt As String

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenChoThuAn = U("Dòng ") & i & U(": chưa có câu hỏi."): Exit Function
        If Len(CellAt(r, 1)) = 0 Then GenChoThuAn = U("Dòng ") & i & U(": chưa có đáp án đúng."): Exit Function
        If Len(CellAt(r, 2)) + Len(CellAt(r, 3)) + Len(CellAt(r, 4)) = 0 Then GenChoThuAn = U("Dòng ") & i & U(": cần ít nhất một đáp án sai."): Exit Function
    Next r
    n = rows.Count
    kindOpt = ChoiceIndex(CStr(opts(2)), Split(AnimalChoices(), "|"))
    If kindOpt = 0 Then kindOpt = 9
    mode = DropMode(opts)
    AddIntroSlide title, TX(U("Bạn thú đang đói và hỏi một câu." & vbCr & "Kéo món ăn có đáp án đúng thả vào miệng bạn thú." & vbCr & "Đúng thì bạn thú ăn ngon lành, sai thì bạn lắc đầu."), _
                            U("The hungry animal asks a question." & vbCr & "Drag the food with the right answer to its mouth." & vbCr & "Right: it eats happily. Wrong: it shakes its head.")), th
    i = 0
    For Each r In rows
        i = i + 1
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("Câu "), U("Question ")) & i & "/" & n
        If kindOpt = 9 Then kind = (i - 1) Mod 8 Else kind = kindOpt - 1
        h = SH * 0.56: ax = SW * 0.19: yFeet = SH * 0.85
        ' Vung mieng (ve truoc de con vat nam tren)
        hz = h * 0.5
        Set zone = s.Shapes.AddShape(msoShapeOval, ax - hz * 0.65, yFeet - h * 0.64 - hz / 2, hz * 1.3, hz)
        zone.Fill.Solid: zone.Fill.ForeColor.RGB = RGB(255, 255, 255): zone.Fill.Transparency = 0.7
        zone.Line.Visible = msoTrue: zone.Line.ForeColor.RGB = th.Accent: zone.Line.Weight = 2.25: zone.Line.DashStyle = msoLineDash
        zone.Name = "CLG_Mouth"
        Set ani = DrawAnimal(s, kind, ax, yFeet, h, "CLG_Animal")
        zone.Tags.Add "CLG_ZONE", "1"
        zone.Tags.Add "CLG_ONOK", "EAT"
        zone.Tags.Add "CLG_PULSE", ani.Name
        AddBubble s, SW * 0.36, SH * 0.14, SW * 0.6, SH * 0.25, CellAt(r, 0), th, "CLG_Question", 0.05
        txt = TX(U("Kéo món ăn đúng vào miệng bạn "), U("Drag the right food to the ")) & AnimalName(kind)
        AddLabel s, SW * 0.38, SH * 0.4, SW * 0.58, SH * 0.06, txt, FS(14), th.Text, th, False, ppAlignCenter
        Set pr = PraiseBox(s, th)
        cnt = 0
        words(0) = CellAt(r, 1)
        For k = 2 To 4
            If Len(CellAt(r, k)) > 0 Then cnt = cnt + 1: words(cnt) = CellAt(r, k)
        Next k
        ReDim order(0 To cnt)
        For k = 0 To cnt
            order(k) = k
        Next k
        ShuffleLongs order
        fw = SW * 0.27: fh = SH * 0.17
        For k = 0 To cnt
            x = SW * IIf(k Mod 2 = 0, 0.39, 0.69)
            y = SH * IIf(k <= 1, 0.48, 0.67)
            If cnt = 1 Then y = SH * 0.55
            txt = words(order(k))
            Set food = AddBox(s, x, y, fw, fh, FoodColor(k), txt, FitFont(txt, fw * 0.8, fh * 0.8, FS(28), 11), RGB(255, 255, 255), th, True, msoShapeFlowchartTerminator, RGB(255, 255, 255))
            food.Line.Weight = 3
            food.Name = "CLG_Food" & (k + 1)
            MakeDraggable food, IIf(order(k) = 0, "1", "0"), (order(k) <> 0)
            If order(k) = 0 Then food.Tags.Add "CLG_OKSHAPE", pr.Name
        Next k
        pr.ZOrder msoBringToFront
        Set b = AnswerBtn(s, th)
        AddDragControls s, b, mode, 1, th
        DragSingle s
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenChoThuAn = ""
End Function

Public Function AnimalChoices() As String
    AnimalChoices = U("Mèo|Cún|Thỏ|Gấu|Gà con|Ếch|Heo|Voi|Mỗi câu một bạn")
End Function

' ---------------------------------------------------------------------------
'  43. GHEP TRANH
' ---------------------------------------------------------------------------
Private Function PieceGrid(ByVal cnt As Long, ByRef cols As Long, ByRef rws As Long) As Long
    Select Case cnt
        Case 4: cols = 2: rws = 2
        Case 9: cols = 3: rws = 3
        Case 12: cols = 4: rws = 3
        Case Else: cols = 3: rws = 2: cnt = 6
    End Select
    PieceGrid = cnt
End Function

Public Function GenGhepTranh(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, k As Long, id As Long, cap As String, cnt As Long, cols As Long, rws As Long
    Dim s As Slide, src As Shape, full As Shape, pc As Shape, cell As Shape, b As Shape, mode As String, guide As Boolean
    Dim aspect As Double, fw As Single, fh As Single, w As Single, h As Single, fx As Single, fy As Single, pw As Single, ph As Single
    Dim ow As Single, oh As Single, sx As Double, sy As Double, c As Long, rr As Long, order() As Long
    Dim ax As Single, ay As Single, aw As Single, ah As Single, gc As Long, gr As Long, stx As Single, sty As Single, txt As String

    i = 0
    For Each r In rows
        i = i + 1
        If Not ImgParse(CellAt(r, 0), id, cap) Then GenGhepTranh = U("Dòng ") & i & U(": cột Tranh cần là hình (bấm vào ô rồi bấm Chèn hình)."): Exit Function
        If ImgFind(id) Is Nothing Then GenGhepTranh = U("Dòng ") & i & U(": không tìm thấy hình ") & ImgToken(id) & U(" trên slide nhập liệu."): Exit Function
    Next r
    n = rows.Count
    guide = (Plain(CStr(opts(2))) = "co")
    mode = DropMode(opts)
    AddIntroSlide title, TX(U("Bức tranh đã bị cắt thành nhiều mảnh." & vbCr & "Kéo từng mảnh thả vào đúng ô trong khung." & vbCr & "Ghép đủ các mảnh để xem bức tranh hoàn chỉnh!"), _
                            U("The picture has been cut into pieces." & vbCr & "Drag each piece into the right place in the frame." & vbCr & "Place all the pieces to see the whole picture!")), th
    Randomize
    i = 0
    For Each r In rows
        i = i + 1
        ImgParse CellAt(r, 0), id, cap
        Set src = ImgFind(id)
        cnt = PieceGrid(CLng(Val(CellAt(r, 2))), cols, rws)
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("Tranh "), U("Picture ")) & i & "/" & n
        ' Khung vua anh, giu ti le
        aspect = src.Width / src.Height
        fw = SW * 0.5: fh = SH * 0.7
        If aspect > fw / fh Then w = fw: h = fw / aspect Else h = fh: w = fh * aspect
        fx = SW * 0.03 + (fw - w) / 2: fy = SH * 0.15 + (fh - h) / 2
        pw = w / cols: ph = h / rws
        src.Copy
        Set full = s.Shapes.Paste.Item(1)
        full.LockAspectRatio = msoFalse
        full.Left = fx: full.Top = fy: full.Width = w: full.Height = h
        full.Name = "CLG_Guide"
        If guide Then
            full.PictureFormat.ColorType = msoPictureWatermark
        Else
            full.Delete
        End If
        For k = 1 To cnt
            c = (k - 1) Mod cols: rr = (k - 1) \ cols
            Set cell = s.Shapes.AddShape(msoShapeRectangle, fx + c * pw, fy + rr * ph, pw, ph)
            If guide Then
                cell.Fill.Visible = msoFalse
            Else
                cell.Fill.Solid: cell.Fill.ForeColor.RGB = Mix(th.Card, th.Bg, 0.5): cell.Fill.Transparency = 0.2
            End If
            cell.Line.Visible = msoTrue: cell.Line.ForeColor.RGB = th.Primary: cell.Line.Weight = 1.5: cell.Line.DashStyle = msoLineDash
            cell.Name = "CLG_Cell" & k
            cell.Tags.Add "CLG_ZONE", CStr(k)
            cell.Tags.Add "CLG_ONE", "1"
        Next k
        ' Cac manh: cat tu anh goc (Crop tinh theo kich thuoc goc cua anh)
        ReDim order(0 To cnt - 1)
        For k = 0 To cnt - 1
            order(k) = k + 1
        Next k
        ShuffleLongs order
        ax = SW * 0.56: ay = SH * 0.15: aw = SW * 0.41: ah = SH * 0.7
        gc = IIf(cnt <= 4, 2, 3)
        gr = (cnt + gc - 1) \ gc
        stx = (aw - pw) / (gc - 1)
        If gr > 1 Then sty = (ah - ph) / (gr - 1) Else sty = 0
        For k = 0 To cnt - 1
            c = (order(k) - 1) Mod cols: rr = (order(k) - 1) \ cols
            src.Copy
            Set pc = s.Shapes.Paste.Item(1)
            pc.LockAspectRatio = msoFalse
            pc.ScaleHeight 1, msoTrue
            pc.ScaleWidth 1, msoTrue
            ow = pc.Width: oh = pc.Height
            sx = ow / w: sy = oh / h
            With pc.PictureFormat
                .CropLeft = c * pw * sx
                .CropRight = (w - (c + 1) * pw) * sx
                .CropTop = rr * ph * sy
                .CropBottom = (h - (rr + 1) * ph) * sy
            End With
            pc.Width = pw: pc.Height = ph
            pc.Left = ax + (k Mod gc) * stx + (Rnd() - 0.5) * SW * 0.01
            pc.Top = ay + (k \ gc) * sty + (Rnd() - 0.5) * SH * 0.01
            If pc.Left + pw > SW * 0.99 Then pc.Left = SW * 0.99 - pw
            If pc.Top + ph > SH * 0.86 Then pc.Top = SH * 0.86 - ph
            pc.Line.Visible = msoTrue: pc.Line.ForeColor.RGB = RGB(255, 255, 255): pc.Line.Weight = 1.5
            pc.Name = "CLG_Piece" & order(k)
            pc.Tags.Add "CLG_HASIMG", "1"
            MakeDraggable pc, CStr(order(k))
        Next k
        Set b = AnswerBtn(s, th)
        AddDragControls s, b, mode, cnt, th
        txt = PraiseText(TX(U("Tuyệt vời! Ghép xong rồi!"), U("Excellent! All done!")))
        If Len(CellAt(r, 1)) > 0 Then txt = txt & vbCr & CellAt(r, 1)
        DoneCheer s, th, txt
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenGhepTranh = ""
End Function

' ---------------------------------------------------------------------------
'  44. NEM BONG VAO RO
' ---------------------------------------------------------------------------
Public Function GenNemBong(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, j As Long, m As Long, key As String, mode As String, letters As String
    Dim s As Slide, board As Shape, rim As Shape, net As Shape, zone As Shape, lab As Shape, ring As Shape, ball As Shape, pr As Shape, b As Shape
    Dim slotW As Single, bw As Single, rw As Single, cx As Single, d As Single, txt As String, okRing As String

    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenNemBong = U("Dòng ") & i & U(": chưa có câu hỏi."): Exit Function
        key = UCase$(Left$(Trim$(CellAt(r, 5)), 1))
        j = InStr(1, "ABCD", key)
        If Len(key) = 0 Or j = 0 Then GenNemBong = U("Dòng ") & i & U(": đáp án đúng phải là A, B, C hoặc D."): Exit Function
        If Len(CellAt(r, j)) = 0 Then GenNemBong = U("Dòng ") & i & U(": phương án ") & key & U(" đang trống."): Exit Function
    Next r
    n = rows.Count
    mode = DropMode(opts, 2)
    AddIntroSlide title, TX(U("Mỗi rổ mang một đáp án." & vbCr & "Kéo quả bóng ném vào rổ có đáp án đúng." & vbCr & "Đúng thì bóng lọt lưới, sai thì bóng bật ra."), _
                            U("Each hoop holds an answer." & vbCr & "Drag the ball into the hoop with the right answer." & vbCr & "Right: swish! Wrong: the ball bounces out.")), th
    i = 0
    For Each r In rows
        i = i + 1
        key = UCase$(Left$(Trim$(CellAt(r, 5)), 1))
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("Câu "), U("Question ")) & i & "/" & n
        txt = CellAt(r, 0)
        AddBox s, SW * 0.04, SH * 0.14, SW * 0.92, SH * 0.17, th.Card, txt, FitFont(txt, SW * 0.88, SH * 0.16, FS(30), 12), th.Text, th, True, -1, th.Primary
        letters = ""
        For j = 1 To 4
            If Len(CellAt(r, j)) > 0 Then letters = letters & Mid$("ABCD", j, 1)
        Next j
        m = Len(letters)
        slotW = SW * 0.92 / m
        bw = slotW * 0.6
        If bw > SW * 0.17 Then bw = SW * 0.17
        rw = bw * 0.72
        Set pr = PraiseBox(s, th)
        For j = 1 To m
            cx = SW * 0.04 + slotW * (j - 0.5)
            Set board = AddBox(s, cx - bw / 2, SH * 0.34, bw, SH * 0.14, RGB(255, 255, 255), Mid$(letters, j, 1), FS(24), th.Primary, th, True, msoShapeRectangle, RGB(120, 120, 120))
            board.Shadow.Visible = msoFalse
            board.TextFrame.VerticalAnchor = msoAnchorTop
            board.Name = "CLG_Board" & j
            Set net = s.Shapes.AddShape(msoShapeFlowchartManualOperation, cx - rw / 2, SH * 0.485, rw, SH * 0.09)
            net.Fill.Solid: net.Fill.ForeColor.RGB = RGB(255, 255, 255): net.Fill.Transparency = 0.35
            net.Line.Visible = msoTrue: net.Line.ForeColor.RGB = RGB(158, 158, 158): net.Line.Weight = 1.5: net.Line.DashStyle = msoLineRoundDot
            net.Name = "CLG_Net" & j
            Set rim = s.Shapes.AddShape(msoShapeOval, cx - rw / 2 - SW * 0.004, SH * 0.47, rw + SW * 0.008, SH * 0.03)
            rim.Fill.Visible = msoFalse
            rim.Line.Visible = msoTrue: rim.Line.ForeColor.RGB = RGB(239, 108, 0): rim.Line.Weight = 4
            rim.Name = "CLG_Rim" & j
            ' Vung tha: bang, vanh va luoi
            Set zone = s.Shapes.AddShape(msoShapeRectangle, cx - bw / 2, SH * 0.33, bw, SH * 0.26)
            zone.Fill.Visible = msoFalse
            zone.Line.Visible = msoTrue: zone.Line.ForeColor.RGB = th.Accent: zone.Line.Weight = 1: zone.Line.Transparency = 0.6: zone.Line.DashStyle = msoLineDash
            zone.Name = "CLG_Hoop" & j
            zone.Tags.Add "CLG_ZONE", Mid$(letters, j, 1)
            zone.Tags.Add "CLG_ONOK", "HOOP"
            zone.Tags.Add "CLG_PULSE", net.Name
            txt = CellAt(r, InStr(1, "ABCD", Mid$(letters, j, 1)))
            Set lab = AddBox(s, cx - slotW * 0.46, SH * 0.61, slotW * 0.92, SH * 0.13, th.Card, txt, FitFont(txt, slotW * 0.85, SH * 0.12, FS(24), 10), th.Text, th, True, -1, Palette(j - 1))
            lab.Name = "CLG_Opt" & j
            If Mid$(letters, j, 1) = key Then
                Set ring = s.Shapes.AddShape(msoShapeRoundedRectangle, lab.Left - SW * 0.006, lab.Top - SW * 0.006, lab.Width + SW * 0.012, lab.Height + SW * 0.012)
                ring.Fill.Visible = msoFalse
                ring.Line.Visible = msoTrue: ring.Line.ForeColor.RGB = th.Good: ring.Line.Weight = 6
                ring.Name = "CLG_OkRing"
                ring.Visible = msoFalse
                okRing = ring.Name
            End If
        Next j
        d = SH * 0.11
        Set ball = DrawBasketball(s, SW * 0.5 - d / 2, SH * 0.76, d)
        ball.Name = "CLG_Ball"
        MakeDraggable ball, key
        ball.Tags.Add "CLG_OKSHAPE", okRing & "|" & pr.Name
        pr.ZOrder msoBringToFront
        Set b = AnswerBtn(s, th)
        AddDragControls s, b, mode, 1, th
        DragSingle s
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenNemBong = ""
End Function

' ===========================================================================
'  Ban 3.3: tro keo tha tu duy
'   45. Can thang bang   46. Di cho   47. Truc thoi gian
' ===========================================================================
' So tu chuoi (bo khoang trang; dau phay thap phan -> cham)
Private Function NumOf(ByVal t As String) As Double
    t = Trim$(Replace(t, " ", ""))
    t = Replace(t, ",", ".")
    NumOf = Val(t)
End Function

' Tim tap con co tong dung bang target (it muc nhat); tra ve chi so 1..n cach nhau dau phay
Private Function FindSubset(ByRef v() As Double, ByVal n As Long, ByVal target As Double) As String
    Dim mask As Long, k As Long, t As Double, cnt As Long, best As Long, bestMask As Long, out As String
    best = n + 1
    For mask = 1 To 2 ^ n - 1
        t = 0: cnt = 0
        For k = 0 To n - 1
            If (mask And 2 ^ k) <> 0 Then t = t + v(k + 1): cnt = cnt + 1
        Next k
        If Abs(t - target) < 0.0001 And cnt < best Then best = cnt: bestMask = mask
    Next mask
    If bestMask = 0 Then Exit Function
    For k = 0 To n - 1
        If (bestMask And 2 ^ k) <> 0 Then
            If Len(out) > 0 Then out = out & ","
            out = out & (k + 1)
        End If
    Next k
    FindSubset = out
End Function

Private Sub SideTag(ByVal shp As Shape, ByVal side As String)
    shp.Tags.Add "CLG_SIDE", side
    shp.Tags.Add "CLG_BT", Trim$(Str$(shp.Top))
End Sub

Private Sub SumButtons(ByVal s As Slide, ByRef th As ThemeT)
    Dim b As Shape
    Set b = AnswerBtn(s, th)
    LinkMacro b, "CLG_TongDapAn"
    Set b = AddBox(s, SW * 0.24, SH * 0.88, SW * 0.14, SH * 0.09, RGB(117, 117, 117), TX(U("Làm lại"), U("Reset")), FS(18), RGB(255, 255, 255), th)
    b.Name = "CLG_RESET"
    LinkMacro b, "CLG_TongLai"
End Sub

Private Function FmtMoney(ByVal v As Double) As String
    FmtMoney = Replace(Format$(v, "#,##0"), ",", ".")
End Function

' ---------------------------------------------------------------------------
'  45. CAN THANG BANG
' ---------------------------------------------------------------------------
Public Function GenCanBang(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, k As Long, m As Long, parts As Variant, w() As Double, target As Double, sol As String
    Dim s As Slide, beam As Shape, shp As Shape, pan As Shape, zone As Shape, obj As Shape, wt As Shape, lbl As Shape, showSum As Boolean
    Dim endX As Single, panW As Single, panTop As Single, beamY As Single, ww As Single, wh As Single, gap As Single, x As Single, txt As String
    Dim side As Long, d0 As Single

    i = 0
    For Each r In rows
        i = i + 1
        target = NumOf(CellAt(r, 1))
        If target <= 0 Then GenCanBang = U("Dòng ") & i & U(": khối lượng ở đĩa trái phải là số lớn hơn 0."): Exit Function
        If Len(Trim$(Replace(CellAt(r, 2), ",", ""))) = 0 Then GenCanBang = U("Dòng ") & i & U(": chưa có quả cân."): Exit Function
        parts = Split(Replace(CellAt(r, 2), ";", ","), ",")
        m = 0
        ReDim w(1 To UBound(parts) + 1)
        For k = 0 To UBound(parts)
            If Len(Trim$(CStr(parts(k)))) > 0 Then
                m = m + 1
                w(m) = Val(Trim$(CStr(parts(k))))
                If w(m) <= 0 Then GenCanBang = U("Dòng ") & i & U(": quả cân """) & Trim$(CStr(parts(k))) & U(""" chưa phải số lớn hơn 0."): Exit Function
            End If
        Next k
        If m < 2 Or m > 10 Then GenCanBang = U("Dòng ") & i & U(": cần từ 2 đến 10 quả cân, cách nhau bằng dấu phẩy."): Exit Function
        If Len(FindSubset(w, m, target)) = 0 Then GenCanBang = U("Dòng ") & i & U(": không có cách chọn quả cân nào có tổng bằng ") & CellAt(r, 1) & U(". Hãy sửa các quả cân."): Exit Function
    Next r
    n = rows.Count
    showSum = (Plain(CStr(opts(2))) = "co")
    AddIntroSlide title, TX(U("Đĩa bên trái đã có một vật nặng." & vbCr & "Kéo các quả cân thả vào đĩa bên phải cho đến khi cân thăng bằng." & vbCr & "Kéo quả cân ra ngoài đĩa để bỏ bớt."), _
                            U("The left pan already holds a weight." & vbCr & "Drag weights onto the right pan until the scale balances." & vbCr & "Drag a weight off the pan to remove it.")), th
    i = 0
    For Each r In rows
        i = i + 1
        target = NumOf(CellAt(r, 1))
        parts = Split(Replace(CellAt(r, 2), ";", ","), ",")
        m = 0
        ReDim w(1 To UBound(parts) + 1)
        For k = 0 To UBound(parts)
            If Len(Trim$(CStr(parts(k)))) > 0 Then m = m + 1: w(m) = Val(Trim$(CStr(parts(k))))
        Next k
        sol = FindSubset(w, m, target)
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("Câu "), U("Question ")) & i & "/" & n
        s.Tags.Add "CLG_SUMGAME", "1"
        s.Tags.Add "CLG_TARGET", Trim$(Str$(target))
        s.Tags.Add "CLG_SOL", sol
        s.Tags.Add "CLG_DY", "0"
        s.Tags.Add "CLG_TXT_SUM", "= "
        s.Tags.Add "CLG_TXT_LESS", TX(U("Đĩa phải còn nhẹ hơn"), U("The right pan is lighter"))
        s.Tags.Add "CLG_TXT_MORE", TX(U("Đĩa phải đang nặng hơn"), U("The right pan is heavier"))
        ' Chan de va don can
        Set shp = s.Shapes.AddShape(msoShapeIsoscelesTriangle, SW * 0.465, SH * 0.42, SW * 0.07, SH * 0.36)
        shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(120, 144, 156): shp.Line.Visible = msoFalse
        shp.Name = "CLG_Stand"
        Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, SW * 0.42, SH * 0.77, SW * 0.16, SH * 0.025)
        shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(84, 110, 122): shp.Line.Visible = msoFalse
        shp.Name = "CLG_Base"
        beamY = SH * 0.42
        Set beam = s.Shapes.AddShape(msoShapeRoundedRectangle, SW * 0.2, beamY - SH * 0.012, SW * 0.6, SH * 0.024)
        beam.Fill.Solid: beam.Fill.ForeColor.RGB = RGB(69, 90, 100): beam.Line.Visible = msoFalse
        beam.Name = "CLG_Beam"
        Set shp = s.Shapes.AddShape(msoShapeOval, SW * 0.5 - SH * 0.02, beamY - SH * 0.02, SH * 0.04, SH * 0.04)
        shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(255, 193, 7): shp.Line.Visible = msoFalse
        shp.Name = "CLG_Pivot"
        panW = SW * 0.22: panTop = SH * 0.64
        For side = 0 To 1
            endX = SW * IIf(side = 0, 0.2, 0.8)
            Set shp = s.Shapes.AddLine(endX, beamY, endX - panW * 0.45, panTop)
            shp.Line.ForeColor.RGB = RGB(120, 120, 120): shp.Line.Weight = 1.5
            shp.Name = "CLG_StringA" & side
            SideTag shp, IIf(side = 0, "L", "R")
            Set shp = s.Shapes.AddLine(endX, beamY, endX + panW * 0.45, panTop)
            shp.Line.ForeColor.RGB = RGB(120, 120, 120): shp.Line.Weight = 1.5
            shp.Name = "CLG_StringB" & side
            SideTag shp, IIf(side = 0, "L", "R")
            Set pan = s.Shapes.AddShape(msoShapeFlowchartManualOperation, endX - panW / 2, panTop, panW, SH * 0.045)
            Paint pan, IIf(side = 0, th.Accent, th.Primary)
            pan.Line.Visible = msoFalse
            pan.Name = "CLG_Pan" & side
            SideTag pan, IIf(side = 0, "L", "R")
        Next side
        ' Vat ben trai
        txt = CellAt(r, 0)
        If Len(txt) > 0 Then txt = txt & vbCr & CellAt(r, 1) Else txt = CellAt(r, 1)
        Set obj = AddBox(s, SW * 0.2 - SW * 0.085, panTop - SH * 0.16, SW * 0.17, SH * 0.16, RGB(255, 241, 118), txt, FitFont(txt, SW * 0.15, SH * 0.15, FS(26), 10), th.Text, th, True, -1, RGB(249, 168, 37))
        obj.Name = "CLG_LeftObj"
        SideTag obj, "L"
        ' Vung tha ben phai (di cung dia phai)
        Set zone = s.Shapes.AddShape(msoShapeRectangle, SW * 0.8 - panW / 2, panTop - SH * 0.24, panW, SH * 0.24)
        zone.Fill.Visible = msoFalse
        zone.Line.Visible = msoTrue: zone.Line.ForeColor.RGB = th.Primary: zone.Line.Weight = 1.5: zone.Line.DashStyle = msoLineDash: zone.Line.Transparency = 0.4
        zone.Name = "CLG_SumZone"
        zone.Tags.Add "CLG_ZONE", "SUM"
        zone.Tags.Add "CLG_REST", "1"
        SideTag zone, "R"
        Set lbl = AddLabel(s, SW * 0.69, panTop + SH * 0.05, SW * 0.22, SH * 0.06, "= 0", FS(20), th.Text, th, True, ppAlignCenter)
        lbl.Name = "CLG_SumLbl"
        SideTag lbl, "R"
        If Not showSum Then lbl.Visible = msoFalse
        Set lbl = AddLabel(s, SW * 0.3, SH * 0.25, SW * 0.4, SH * 0.07, TX(U("Đĩa phải còn nhẹ hơn"), U("The right pan is lighter")), FS(18), th.Text, th, True, ppAlignCenter)
        lbl.Name = "CLG_SumMsg"
        PraiseBox s, th
        ' Luc dau dia phai trong: can nghieng ve ben trai
        d0 = SW * 0.3 * Sin(-14 * 3.14159265 / 180)
        beam.Rotation = 346
        For Each shp In s.Shapes
            If shp.Tags("CLG_SIDE") = "L" Then shp.Top = Val(shp.Tags("CLG_BT")) - d0
            If shp.Tags("CLG_SIDE") = "R" Then shp.Top = Val(shp.Tags("CLG_BT")) + d0
        Next shp
        s.Tags.Add "CLG_DY", Trim$(Str$(d0))
        ' Qua can
        gap = SW * 0.012
        ww = (SW * 0.88 - gap * (m - 1)) / m
        If ww > SW * 0.09 Then ww = SW * 0.09
        wh = SH * 0.09
        x = (SW - (m * ww + (m - 1) * gap)) / 2
        For k = 1 To m
            Set wt = AddBox(s, x + (k - 1) * (ww + gap), SH * 0.775, ww, wh, RGB(84, 110, 122), CStr(w(k)), FitFont(CStr(w(k)), ww * 0.8, wh * 0.7, FS(22), 10), RGB(255, 255, 255), th, True, msoShapeTrapezoid, RGB(255, 255, 255))
            wt.Name = "CLG_Weight" & k
            wt.Tags.Add "CLG_VAL", Trim$(Str$(w(k)))
            wt.Tags.Add "CLG_IDX", CStr(k)
            MakeDraggable wt, ""
        Next k
        SumButtons s, th
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenCanBang = ""
End Function

' ---------------------------------------------------------------------------
'  46. DI CHO
' ---------------------------------------------------------------------------
Private Function NoteColor(ByVal v As Double) As Long
    Select Case v
        Case Is <= 1000: NoteColor = RGB(141, 110, 99)
        Case Is <= 2000: NoteColor = RGB(121, 85, 72)
        Case Is <= 5000: NoteColor = RGB(84, 110, 122)
        Case Is <= 10000: NoteColor = RGB(191, 120, 40)
        Case Is <= 20000: NoteColor = RGB(30, 110, 180)
        Case Is <= 50000: NoteColor = RGB(194, 70, 120)
        Case Is <= 100000: NoteColor = RGB(56, 142, 60)
        Case Is <= 200000: NoteColor = RGB(165, 70, 40)
        Case Else: NoteColor = RGB(0, 131, 143)
    End Select
End Function

Public Function GenDiCho(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, k As Long, j As Long, nd As Long, per As Long, cnt As Long, parts As Variant
    Dim den() As Double, v() As Double, price As Double, sol As String, txt As String
    Dim s As Slide, goods As Shape, zone As Shape, lbl As Shape, note As Shape
    Dim nw As Single, nh As Single, gap As Single, x0 As Single

    parts = Split(Replace(CStr(opts(2)), ";", ","), ",")
    ReDim den(1 To 12)
    For k = 0 To UBound(parts)
        If Val(Trim$(CStr(parts(k)))) > 0 Then
            nd = nd + 1
            If nd > 9 Then GenDiCho = U("Tùy chọn Các tờ tiền: tối đa 9 loại."): Exit Function
            den(nd) = Val(Trim$(CStr(parts(k)))) * 1000
        End If
    Next k
    If nd = 0 Then nd = 6: den(1) = 1000: den(2) = 2000: den(3) = 5000: den(4) = 10000: den(5) = 20000: den(6) = 50000
    If nd > 9 Then GenDiCho = U("Tùy chọn Các tờ tiền: tối đa 9 loại."): Exit Function
    per = CLng(Val(CStr(opts(3))))
    If per < 1 Then per = 2
    If per > 3 Then per = 3
    cnt = nd * per
    ReDim v(1 To cnt)
    For k = 1 To nd
        For j = 1 To per
            v((k - 1) * per + j) = den(k)
        Next j
    Next k
    i = 0
    For Each r In rows
        i = i + 1
        If Len(CellAt(r, 0)) = 0 Then GenDiCho = U("Dòng ") & i & U(": chưa có món hàng."): Exit Function
        price = Val(Replace(Replace(Replace(CellAt(r, 1), ".", ""), ",", ""), " ", ""))
        If price <= 0 Then GenDiCho = U("Dòng ") & i & U(": giá phải là số, ví dụ 15000."): Exit Function
        If cnt <= 14 Then
            If Len(FindSubset(v, cnt, price)) = 0 Then GenDiCho = U("Dòng ") & i & U(": không trả đúng được giá ") & FmtMoney(price) & U(" bằng các tờ tiền đã chọn. Hãy sửa giá hoặc tùy chọn Các tờ tiền."): Exit Function
        End If
    Next r
    n = rows.Count
    AddIntroSlide title, TX(U("Em đi chợ mua hàng." & vbCr & "Kéo các tờ tiền thả vào ví để trả đúng giá món hàng." & vbCr & "Kéo tờ tiền ra ngoài ví để lấy lại."), _
                            U("Let's go shopping." & vbCr & "Drag banknotes into the wallet to pay the exact price." & vbCr & "Drag a note out of the wallet to take it back.")), th
    i = 0
    For Each r In rows
        i = i + 1
        price = Val(Replace(Replace(Replace(CellAt(r, 1), ".", ""), ",", ""), " ", ""))
        If cnt <= 14 Then sol = FindSubset(v, cnt, price) Else sol = ""
        Set s = NewGameSlide(th)
        AddTitleBar s, title, th, TX(U("Lượt "), U("Round ")) & i & "/" & n
        s.Tags.Add "CLG_SUMGAME", "1"
        s.Tags.Add "CLG_MONEY", "1"
        s.Tags.Add "CLG_TARGET", Trim$(Str$(price))
        s.Tags.Add "CLG_SOL", sol
        s.Tags.Add "CLG_UNIT", TX(U(" đồng"), " VND")
        s.Tags.Add "CLG_TXT_SUM", TX(U("Đã đưa: "), U("Paid: "))
        s.Tags.Add "CLG_TXT_LESS", TX(U("Chưa đủ tiền"), U("Not enough yet"))
        s.Tags.Add "CLG_TXT_MORE", TX(U("Đưa thừa! Người bán trả lại bao nhiêu?"), U("Too much! How much change?"))
        Set goods = AddBox(s, SW * 0.04, SH * 0.14, SW * 0.3, SH * 0.33, th.Card, CellAt(r, 0), FitFont(CellAt(r, 0), SW * 0.27, SH * 0.3, FS(40), 12), th.Text, th, True, -1, th.Accent)
        goods.Name = "CLG_Goods"
        txt = TX(U("Giá: "), U("Price: ")) & FmtMoney(price) & TX(U(" đồng"), " VND")
        Set lbl = AddBox(s, SW * 0.04, SH * 0.485, SW * 0.3, SH * 0.075, RGB(255, 193, 7), txt, FitFont(txt, SW * 0.28, SH * 0.07, FS(24), 10), th.Text, th, True, msoShapeFlowchartPunchedTape)
        lbl.Name = "CLG_Price"
        Set zone = AddBox(s, SW * 0.38, SH * 0.14, SW * 0.58, SH * 0.33, Mix(th.Card, th.Bg, 0.5), "", FS(12), th.Text, th, False, -1, th.Primary)
        zone.Line.DashStyle = msoLineDash: zone.Line.Weight = 2.25
        DropHint zone, th.Primary, th
        zone.TextFrame.TextRange.Text = TX(U("Ví tiền: thả tiền vào đây"), U("Wallet: drop money here"))
        zone.Name = "CLG_SumZone"
        zone.Tags.Add "CLG_ZONE", "SUM"
        Set lbl = AddLabel(s, SW * 0.38, SH * 0.485, SW * 0.28, SH * 0.07, TX(U("Đã đưa: 0 đồng"), U("Paid: 0 VND")), FS(18), th.Text, th, True, ppAlignLeft)
        lbl.Name = "CLG_SumLbl"
        Set lbl = AddLabel(s, SW * 0.66, SH * 0.485, SW * 0.3, SH * 0.07, TX(U("Chưa đủ tiền"), U("Not enough yet")), FS(16), th.Text, th, True, ppAlignRight)
        lbl.Name = "CLG_SumMsg"
        PraiseBox s, th
        ' Moi loai tien mot cot, cac to chong lech nhau
        gap = SW * 0.015
        nw = (SW * 0.92 - gap * (nd - 1)) / nd
        If nw > SW * 0.15 Then nw = SW * 0.15
        nh = nw * 0.5
        x0 = (SW - (nd * nw + (nd - 1) * gap)) / 2
        For k = 1 To nd
            For j = 1 To per
                txt = FmtMoney(den(k))
                Set note = AddBox(s, x0 + (k - 1) * (nw + gap) + (j - 1) * SW * 0.006, SH * 0.6 + (j - 1) * SH * 0.05, nw, nh, NoteColor(den(k)), txt, FitFont(txt, nw * 0.8, nh * 0.7, FS(20), 9), RGB(255, 255, 255), th, True, msoShapeRectangle, RGB(255, 255, 255))
                note.Name = "CLG_Note" & ((k - 1) * per + j)
                note.Tags.Add "CLG_VAL", Trim$(Str$(den(k)))
                note.Tags.Add "CLG_IDX", CStr((k - 1) * per + j)
                MakeDraggable note, ""
            Next j
        Next k
        SumButtons s, th
        AddNextButton s, th
    Next r
    AddEndSlide title, th
    GenDiCho = ""
End Function

' ---------------------------------------------------------------------------
'  47. TRUC THOI GIAN
' ---------------------------------------------------------------------------
Public Function GenTrucTG(ByVal rows As Collection, ByVal opts As Variant, ByVal title As String, ByRef th As ThemeT) As String
    Dim r As Variant, i As Long, n As Long, k As Long, j As Long, t As Long, mode As String, showEnds As Boolean
    Dim ev() As String, yr() As Double, ys() As String, ord() As Long, bank() As Long, mn As Double, mx As Double
    Dim s As Slide, ax As Shape, zone As Shape, dot As Shape, ylab As Shape, card As Shape, ln As Shape, btn As Shape
    Dim ax0 As Single, ax1 As Single, ay As Single, cw As Single, ch As Single, x As Single, zx As Single, zy As Single, perRow As Long
    Dim above As Boolean

    n = rows.Count
    ReDim ev(1 To n): ReDim yr(1 To n): ReDim ys(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        ev(i) = CellAt(r, 0): ys(i) = Trim$(CellAt(r, 1))
        If Len(ev(i)) = 0 Then GenTrucTG = U("Dòng ") & i & U(": chưa có sự kiện."): Exit Function
        If Len(ys(i)) = 0 Or Not IsNumeric(Replace(ys(i), ",", ".")) Then GenTrucTG = U("Dòng ") & i & U(": cột Năm phải là số (năm trước Công nguyên ghi số âm, ví dụ -258)."): Exit Function
        yr(i) = NumOf(ys(i))
        For j = 1 To i - 1
            If yr(j) = yr(i) Then GenTrucTG = U("Dòng ") & i & U(": trùng năm với dòng ") & j & U("; mỗi sự kiện cần một năm khác nhau."): Exit Function
        Next j
    Next r
    mode = DropMode(opts)
    showEnds = (Plain(CStr(opts(2))) = "co")
    ' Thu tu theo nam
    ReDim ord(1 To n)
    For i = 1 To n
        ord(i) = i
    Next i
    For i = 1 To n - 1
        For j = i + 1 To n
            If yr(ord(j)) < yr(ord(i)) Then t = ord(i): ord(i) = ord(j): ord(j) = t
        Next j
    Next i
    mn = yr(ord(1)): mx = yr(ord(n))
    AddIntroSlide title, TX(U("Các sự kiện đang bị xáo trộn ở phía trên." & vbCr & "Kéo từng thẻ thả vào đúng mốc trên trục thời gian." & vbCr & "Đúng thì thẻ nằm vào mốc và hiện năm."), _
                            U("The events are mixed up at the top." & vbCr & "Drag each card to the right point on the timeline." & vbCr & "A right card snaps into place and shows the year.")), th
    Set s = NewGameSlide(th)
    AddTitleBar s, title, th, n & TX(U(" sự kiện"), U(" events"))
    ax0 = SW * 0.08: ax1 = SW * 0.92: ay = SH * 0.53
    Set ax = s.Shapes.AddLine(ax0 - SW * 0.02, ay, ax1 + SW * 0.03, ay)
    ax.Line.ForeColor.RGB = th.Primary: ax.Line.Weight = 4
    ax.Line.EndArrowheadStyle = msoArrowheadTriangle
    ax.Name = "CLG_Axis"
    If showEnds Then
        AddLabel s, SW * 0.0, ay + SH * 0.01, ax0 + SW * 0.02, SH * 0.05, ys(ord(1)), FS(14), th.Text, th, True, ppAlignCenter
        AddLabel s, ax1 - SW * 0.02, ay + SH * 0.01, SW - ax1 + SW * 0.02, SH * 0.05, ys(ord(n)), FS(14), th.Text, th, True, ppAlignCenter
    End If
    perRow = (n + 1) \ 2
    cw = (SW * 0.92 - SW * 0.015 * (perRow - 1)) / perRow
    If cw > SW * 0.2 Then cw = SW * 0.2
    ch = SH * 0.085
    For k = 1 To n
        i = ord(k)
        x = ax0 + (yr(i) - mn) / (mx - mn) * (ax1 - ax0)
        above = (k Mod 2 = 1)
        zx = x - cw / 2
        If zx < SW * 0.01 Then zx = SW * 0.01
        If zx + cw > SW * 0.99 Then zx = SW * 0.99 - cw
        zy = IIf(above, SH * 0.34, SH * 0.6)
        Set ln = s.Shapes.AddLine(x, ay, x, IIf(above, zy + SH * 0.11, zy))
        ln.Line.ForeColor.RGB = th.Primary: ln.Line.Weight = 1.25: ln.Line.DashStyle = msoLineDash
        ln.Name = "CLG_Stem" & i
        Set zone = s.Shapes.AddShape(msoShapeRoundedRectangle, zx, zy, cw, SH * 0.11)
        zone.Fill.Solid: zone.Fill.ForeColor.RGB = Mix(th.Card, th.Bg, 0.5): zone.Fill.Transparency = 0.3
        zone.Line.Visible = msoTrue: zone.Line.ForeColor.RGB = th.Primary: zone.Line.Weight = 1.5: zone.Line.DashStyle = msoLineDash
        zone.Name = "CLG_Mark" & i
        zone.Tags.Add "CLG_ZONE", CStr(i)
        zone.Tags.Add "CLG_ONE", "1"
        Set dot = s.Shapes.AddShape(msoShapeOval, x - SH * 0.015, ay - SH * 0.015, SH * 0.03, SH * 0.03)
        dot.Fill.Solid: dot.Fill.ForeColor.RGB = th.Accent: dot.Line.ForeColor.RGB = RGB(255, 255, 255): dot.Line.Weight = 1.5
        dot.Name = "CLG_Dot" & i
        Set ylab = AddBox(s, x - SW * 0.05, IIf(above, ay + SH * 0.02, ay - SH * 0.065), SW * 0.1, SH * 0.045, th.Good, ys(i), FS(14), th.OnPrimary, th)
        ylab.Name = "CLG_Year" & i
        ylab.Visible = msoFalse
    Next k
    ' Ngan hang the (hai hang phia tren)
    ReDim bank(0 To n - 1)
    For k = 0 To n - 1
        bank(k) = k + 1
    Next k
    ShuffleLongs bank
    For k = 0 To n - 1
        i = bank(k)
        j = k \ perRow
        t = IIf(j = 0, perRow, n - perRow)
        x = (SW - (t * cw + (t - 1) * SW * 0.015)) / 2 + (k Mod perRow) * (cw + SW * 0.015)
        Set card = AddBox(s, x, SH * 0.14 + j * (ch + SH * 0.012), cw, ch, th.Card, ev(i), FitFont(ev(i), cw * 0.9, ch * 0.9, FS(18), 8), th.Text, th, True, -1, Palette(k))
        card.Name = "CLG_Event" & i
        MakeDraggable card, CStr(i)
        card.Tags.Add "CLG_OKSHAPE", "CLG_Year" & i
        card.Tags.Add "CLG_OKKEEP", "2"
    Next k
    Set btn = AnswerBtn(s, th)
    AddDragControls s, btn, mode, n, th
    AddNextButton s, th
    AddEndSlide title, th
    GenTrucTG = ""
End Function
