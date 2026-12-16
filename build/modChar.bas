Attribute VB_Name = "modChar"
' ===========================================================================
'  Bo nhan vat ve bang hinh khoi cua PowerPoint (khong can file anh)
'   DrawKid: hoc sinh, ao theo mau doi, 8 tu the; tra ve nhom hinh
'   DrawOwl: linh vat Cu Meo;  DrawCup: cup chien thang
'  Toa do theo diem; x, yFeet = giua hai ban chan; h = chieu cao nhan vat
' ===========================================================================
Option Explicit

Private Const PI As Double = 3.14159265358979

' Nhan vat bat/tat, so nguoi moi doi, tron ngau nhien (doc tu Tuy chinh khi tao)
Public gCharOn As Boolean
Public gCharN As Long
Public gCharMix As Boolean
Public gCharTeen As Boolean
' Hieu ung dong: 0 tat, 1 nhe (mat lap lanh, dau lac), 2 vui nhon (nhun nhay, tay chan cu dong)
Public gCharAnim As Long
' True: ve nhan vat thanh mot nhom, khong tach bo phan (dung khi nhom co hieu ung rieng)
Public gCharNoParts As Boolean

Private mNames() As String
Private mCount As Long
' Che do tach bo phan: moi bo phan la mot hinh rieng tren slide, cung tag CLG_KID = mOwnerNow
Private mParts As Boolean
Private mPartStart As Long
Private mPartList() As String
Private mPartN As Long
Private mOwner As String
Private mOwnerNow As String
Private mSeq As Long
' Hoc sinh cam co doi (DrawKidFlag)
Private mFlag As Boolean
Private mFlagCol As Long
' Nha tham hiem (DrawExplorer): mu rong vanh va ba lo
Private mExplorer As Boolean

' Mau doi mac dinh: do, xanh duong, xanh la, vang, tim, cam
Public Function TeamColor(ByVal i As Long) As Long
    Select Case (i Mod 6)
        Case 0: TeamColor = RGB(211, 47, 47)
        Case 1: TeamColor = RGB(25, 118, 210)
        Case 2: TeamColor = RGB(56, 142, 60)
        Case 3: TeamColor = RGB(249, 168, 37)
        Case 4: TeamColor = RGB(123, 31, 162)
        Case Else: TeamColor = RGB(239, 108, 0)
    End Select
End Function

Private Function SkinColor(ByVal i As Long) As Long
    Select Case (i Mod 3)
        Case 0: SkinColor = RGB(255, 224, 189)
        Case 1: SkinColor = RGB(241, 194, 150)
        Case Else: SkinColor = RGB(198, 134, 90)
    End Select
End Function

Private Function HairColor(ByVal i As Long) As Long
    Select Case (i Mod 3)
        Case 0: HairColor = RGB(40, 30, 25)
        Case 1: HairColor = RGB(90, 55, 30)
        Case Else: HairColor = RGB(20, 20, 20)
    End Select
End Function

Private Function Darker(ByVal c As Long, ByVal f As Double) As Long
    Darker = RGB((c And &HFF&) * f, ((c \ &H100&) And &HFF&) * f, ((c \ &H10000) And &HFF&) * f)
End Function

' ---------------------------------------------------------------------------
'  Hinh co ban
' ---------------------------------------------------------------------------
Private Function UniqName(ByVal pre As String) As String
    mSeq = mSeq + 1
    UniqName = pre & Format$(Timer * 100, "0") & "_" & mSeq & "_" & Int(Rnd() * 100000)
End Function

Private Sub Keep(ByVal shp As Shape)
    shp.Line.Visible = msoFalse
    shp.Shadow.Visible = msoFalse
    mCount = mCount + 1
    If mCount > UBound(mNames) Then ReDim Preserve mNames(0 To mCount * 2)
    shp.Name = UniqName("CLGc")
    mNames(mCount - 1) = shp.Name
    On Error Resume Next
    shp.TextFrame.TextRange.Text = ""
End Sub

Private Function Ov(ByVal s As Slide, ByVal cx As Single, ByVal cy As Single, ByVal rx As Single, ByVal ry As Single, ByVal col As Long) As Shape
    Dim shp As Shape
    Set shp = s.Shapes.AddShape(msoShapeOval, cx - rx, cy - ry, rx * 2, ry * 2)
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = col
    Keep shp
    Set Ov = shp
End Function

' Doan bo tron hai dau tu (ax, ay) den (bx, by), day w
Private Function Seg(ByVal s As Slide, ByVal ax As Single, ByVal ay As Single, ByVal bx As Single, ByVal by As Single, _
                     ByVal w As Single, ByVal col As Long, Optional ByVal roundness As Single = 0.5) As Shape
    Dim shp As Shape, L As Single, cx As Single, cy As Single, ang As Double
    L = Sqr((bx - ax) ^ 2 + (by - ay) ^ 2) + w
    cx = (ax + bx) / 2: cy = (ay + by) / 2
    Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, cx - L / 2, cy - w / 2, L, w)
    shp.Adjustments(1) = roundness
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = col
    If Abs(bx - ax) < 0.001 Then
        ang = IIf(by >= ay, 90, 270)
    Else
        ang = Atn((by - ay) / (bx - ax)) * 180 / PI
        If bx < ax Then ang = ang + 180
    End If
    If ang < 0 Then ang = ang + 360
    If ang >= 360 Then ang = ang - 360
    shp.Rotation = ang
    Keep shp
    Set Seg = shp
End Function

' Doan an (khong mau) doi xung voi doan that qua diem (ax, ay): dua tam nhom ve khop vai / hong
Private Sub Ghost(ByVal s As Slide, ByVal ax As Single, ByVal ay As Single, ByVal bx As Single, ByVal by As Single, ByVal w As Single)
    Dim shp As Shape
    If Not mParts Then Exit Sub
    Set shp = Seg(s, ax, ay, 2 * ax - bx, 2 * ay - by, w, RGB(255, 255, 255))
    shp.Fill.Visible = msoFalse
End Sub

' Hinh chu D (phang mot ben, tron mot ben), xoay de lam toc, mieng
Private Function Dome(ByVal s As Slide, ByVal cx As Single, ByVal cy As Single, ByVal vw As Single, ByVal vh As Single, _
                      ByVal rot As Single, ByVal col As Long) As Shape
    Dim shp As Shape, w0 As Single, h0 As Single
    ' rot 270: tron phia tren; 90: tron phia duoi (khung chua xoay: rong = vh, cao = vw)
    w0 = vh: h0 = vw
    Set shp = s.Shapes.AddShape(msoShapeFlowchartDelay, cx - w0 / 2, cy - h0 / 2, w0, h0)
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = col
    shp.Rotation = rot
    Keep shp
    Set Dome = shp
End Function

Private Sub BeginChar(ByVal owner As String, Optional ByVal allowParts As Boolean = True)
    mCount = 0
    ReDim mNames(0 To 40)
    mPartN = 0
    ReDim mPartList(0 To 15)
    mParts = (gCharAnim > 0 And Not gCharNoParts And allowParts)
    mOwnerNow = owner
    If Len(mOwnerNow) = 0 Then mOwnerNow = UniqName("CLGk")
End Sub

Private Sub BeginPart()
    mPartStart = mCount
End Sub

' Che do tach bo phan: gom cac hinh ve tu BeginPart thanh mot bo phan; che do nhom: khong lam gi
Private Function EndPart(ByVal s As Slide) As Shape
    Dim arr() As Variant, i As Long, g As Shape
    If Not mParts Then Exit Function
    If mCount <= mPartStart Then Exit Function
    If mCount - mPartStart = 1 Then
        Set g = s.Shapes(mNames(mPartStart))
    Else
        ReDim arr(0 To mCount - mPartStart - 1)
        For i = mPartStart To mCount - 1
            arr(i - mPartStart) = mNames(i)
        Next i
        Set g = s.Shapes.Range(arr).Group
        g.Name = UniqName("CLGp")
    End If
    g.Tags.Add "CLG_KID", mOwnerNow
    g.Tags.Add "CLG_CHAR", "1"
    If mPartN > UBound(mPartList) Then ReDim Preserve mPartList(0 To mPartN * 2)
    mPartList(mPartN) = g.Name
    mPartN = mPartN + 1
    mPartStart = mCount
    Set EndPart = g
End Function

' Ket thuc nhan vat. Che do nhom: gom tat ca thanh mot nhom ten nm.
' Che do bo phan: tao khung an (x, y, w, h) ten nm lam moc de macro di chuyen ca nhom bo phan.
Private Function EndChar(ByVal s As Slide, ByVal nm As String, Optional ByVal bx As Single = 0, Optional ByVal by As Single = 0, _
                         Optional ByVal bw As Single = 0, Optional ByVal bh As Single = 0) As Shape
    Dim arr() As Variant, i As Long, g As Shape
    If mParts Then
        Set g = s.Shapes.AddShape(msoShapeRectangle, bx, by, bw, bh)
        g.Fill.Visible = msoFalse
        g.Line.Visible = msoFalse
        g.Name = IIf(Len(nm) > 0, nm, UniqName("CLGa"))
        ' Dat xuong duoi de khong che cac nut bam
        g.ZOrder msoSendToBack
    Else
        ReDim arr(0 To mCount - 1)
        For i = 0 To mCount - 1
            arr(i) = mNames(i)
        Next i
        Set g = s.Shapes.Range(arr).Group
        If Len(nm) > 0 Then g.Name = nm
    End If
    g.Tags.Add "CLG_CHAR", "1"
    g.Tags.Add "CLG_KID", mOwnerNow
    Set EndChar = g
End Function

' ---------------------------------------------------------------------------
'  Hieu ung dong (chay khi trinh chieu, khong can macro)
'  Them vao dau trinh tu chinh, "cung luc voi truoc": bat dau ngay khi vao slide, lap den het slide
' ---------------------------------------------------------------------------
Private Function NumStr(ByVal v As Double) As String
    NumStr = Replace(Format$(v, "0.00000"), ",", ".")
End Function

Private Function FxBase(ByVal s As Slide, ByVal shp As Shape, ByVal effId As Long, ByVal dur As Single, _
                        ByVal delay As Single, ByVal autoRev As Boolean) As Effect
    Dim e As Effect
    On Error Resume Next
    Set e = s.TimeLine.MainSequence.AddEffect(shp, effId, , msoAnimTriggerWithPrevious, 1)
    If e Is Nothing Then Exit Function
    e.Timing.Duration = dur
    e.Timing.TriggerDelayTime = delay
    e.Timing.AutoReverse = IIf(autoRev, msoTrue, msoFalse)
    e.Timing.RepeatCount = 9999
    Set FxBase = e
End Function

' Di chuyen qua lai (dx, dy theo diem) - nhun nhay, keo giat
Private Sub FxMove(ByVal s As Slide, ByVal shp As Shape, ByVal dx As Single, ByVal dy As Single, ByVal dur As Single, _
                   ByVal delay As Single, Optional ByVal autoRev As Boolean = True)
    Dim e As Effect
    Set e = FxBase(s, shp, msoAnimEffectPathUp, dur, delay, autoRev)
    If e Is Nothing Then Exit Sub
    On Error Resume Next
    e.Behaviors(1).MotionEffect.Path = "M 0 0 L " & NumStr(dx / SW) & " " & NumStr(dy / SH) & " E"
    e.Timing.Accelerate = 0.3
    e.Timing.Decelerate = 0.3
End Sub

' Xoay qua lai quanh tam bo phan: dat goc dau rot0, quay them amt do roi quay ve
Private Sub FxSwing(ByVal s As Slide, ByVal shp As Shape, ByVal rot0 As Single, ByVal amt As Single, ByVal dur As Single, ByVal delay As Single)
    Dim e As Effect
    If shp Is Nothing Then Exit Sub
    shp.Rotation = shp.Rotation + rot0
    Set e = FxBase(s, shp, msoAnimEffectSpin, dur, delay, True)
    If e Is Nothing Then Exit Sub
    On Error Resume Next
    e.EffectParameters.Amount = amt
End Sub

Private Sub FxTeeter(ByVal s As Slide, ByVal shp As Shape, ByVal dur As Single, ByVal delay As Single)
    If shp Is Nothing Then Exit Sub
    FxBase s, shp, msoAnimEffectTeeter, dur, delay, False
End Sub

Private Sub FxTwinkle(ByVal s As Slide, ByVal shp As Shape, ByVal dur As Single, ByVal delay As Single)
    Dim e As Effect
    If shp Is Nothing Then Exit Sub
    Set e = FxBase(s, shp, msoAnimEffectGrowShrink, dur, delay, True)
    If e Is Nothing Then Exit Sub
    On Error Resume Next
    e.EffectParameters.Size = 190
End Sub

' Nhun / keo giat ca nhan vat: ap cung mot chuyen dong cho moi bo phan de chung di cung nhau
Private Sub FxAll(ByVal s As Slide, ByVal dx As Single, ByVal dy As Single, ByVal dur As Single, ByVal delay As Single)
    Dim i As Long
    For i = 0 To mPartN - 1
        FxMove s, s.Shapes(mPartList(i)), dx, dy, dur, delay
    Next i
End Sub

' ---------------------------------------------------------------------------
'  Hoc sinh
'  pose: STAND, WAVE, CHEER, JUMP, SAD, PULL, POINT, RUN
'  face: 1 nhin sang phai, -1 nhin sang trai;  idx: chon mau da, toc, nam/nu
'  Tra ve: nhom hinh (khi tat hieu ung) hoac khung moc an (khi co hieu ung)
' ---------------------------------------------------------------------------
Public Function DrawKid(ByVal s As Slide, ByVal x As Single, ByVal yFeet As Single, ByVal h As Single, ByVal shirt As Long, _
                        ByVal pose As String, ByVal idx As Long, Optional ByVal face As Long = 1, Optional ByVal nm As String = "") As Shape
    Dim u As Single, lean As Single, hipX As Single, hipY As Single, nkX As Single, nkY As Single
    Dim hx As Single, hy As Single, hr As Single, shX As Single, shY As Single, girl As Boolean
    Dim skin As Long, hair As Long, pants As Long, shoe As Long, f1 As Single, f2 As Single, fy As Single
    Dim hand(1 To 2, 1 To 2) As Single, k As Long, shp As Shape, ex As Single, ey As Single
    Dim legsSep As Boolean, armsSep As Boolean, pLeg(1 To 2) As Shape, pArm(1 To 2) As Shape
    Dim pHead As Shape, pSp(1 To 2) As Shape, pTear As Shape, dl As Single, owner As String, pFlag As Shape

    If face = 0 Then face = 1
    u = h / 10
    If gCharMix Then
        skin = SkinColor(idx): hair = HairColor(idx * 2 + 1): girl = ((idx Mod 2) = 1)
    Else
        skin = SkinColor(0): hair = HairColor(0): girl = False
    End If
    pants = RGB(55, 71, 120): shoe = RGB(60, 60, 60)
    lean = 0
    If pose = "PULL" Then lean = 1.6 * u * -face
    If pose = "RUN" Then lean = 0.6 * u * face

    owner = mOwner
    If Len(owner) = 0 Then owner = nm
    BeginChar owner
    legsSep = mParts And gCharAnim >= 2 And (pose = "RUN" Or pose = "PULL")
    armsSep = mParts And gCharAnim >= 2 And pose <> "SAD" And pose <> "PULL" And Not mFlag
    hipX = x + lean * 0.3: hipY = yFeet - 3.6 * u
    nkX = x + lean: nkY = yFeet - 6.4 * u
    If gCharTeen Then
        hr = 1.35 * u
        hx = nkX + lean * 0.15: hy = nkY - hr - 0.1 * u
    Else
        hr = 1.75 * u
        hx = nkX + lean * 0.15: hy = yFeet - 7.9 * u
    End If

    ' Co doi cam o tay phai (ve truoc de can co nam sau ban tay)
    If mFlag Then
        BeginPart
        Set shp = s.Shapes.AddShape(msoShapeRectangle, x + 2.45 * u, yFeet - 12# * u, 0.3 * u, 4.4 * u)
        shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(93, 64, 55)
        Keep shp
        Set shp = s.Shapes.AddShape(msoShapeFlowchartPunchedTape, x + 2.75 * u, yFeet - 12# * u, 2.2 * u, 1.6 * u)
        shp.Fill.Solid: shp.Fill.ForeColor.RGB = mFlagCol
        Keep shp
        shp.Line.Visible = msoTrue: shp.Line.ForeColor.RGB = RGB(255, 255, 255): shp.Line.Weight = 1
        Set pFlag = EndPart(s)
    End If

    ' Chan va giay
    fy = yFeet - 0.3 * u
    Select Case pose
        Case "PULL": f1 = x - 1.2 * u * face: f2 = x + 0.6 * u * face
        Case "RUN": f1 = x - 1.4 * u * face: f2 = x + 1.2 * u * face
        Case "JUMP": f1 = x - 0.8 * u: f2 = x + 0.8 * u: fy = yFeet - 1.2 * u
        Case Else: f1 = x - 0.6 * u: f2 = x + 0.6 * u
    End Select
    BeginPart
    Seg s, hipX - 0.4 * u, hipY, f1, fy, 1# * u, pants
    Ov s, f1 + 0.15 * u * face, fy + 0.05 * u, 0.75 * u, 0.4 * u, shoe
    If legsSep Then
        Ghost s, hipX - 0.4 * u, hipY, f1, fy, 1# * u
        Set pLeg(1) = EndPart(s)
        BeginPart
    End If
    Seg s, hipX + 0.4 * u, hipY, f2, fy, 1# * u, pants
    Ov s, f2 + 0.15 * u * face, fy + 0.05 * u, 0.75 * u, 0.4 * u, shoe
    If legsSep Then
        Ghost s, hipX + 0.4 * u, hipY, f2, fy, 1# * u
        Set pLeg(2) = EndPart(s)
        BeginPart
    End If

    ' Ba lo nha tham hiem (sau lung, ve truoc than ao)
    If mExplorer Then
        Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, nkX - face * 1.55 * u - 0.75 * u, nkY + 0.2 * u, 1.5 * u, hipY - nkY - 0.2 * u)
        shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(121, 134, 63)
        Keep shp
    End If

    ' Than ao
    If girl And lean = 0 Then
        Set shp = s.Shapes.AddShape(msoShapeTrapezoid, nkX - 1.6 * u, nkY - 0.2 * u, 3.2 * u, hipY - nkY + 0.9 * u)
        shp.Fill.Solid: shp.Fill.ForeColor.RGB = shirt
        shp.Adjustments(1) = 0.3
        Keep shp
    Else
        Seg s, nkX, nkY + 0.6 * u, hipX, hipY - 0.2 * u, 2.6 * u, shirt, 0.35
    End If
    Ov s, nkX, nkY, 0.55 * u, 0.35 * u, Darker(shirt, 0.75)
    If armsSep Then EndPart s

    ' Tay
    shX = nkX: shY = nkY + 0.6 * u
    Select Case pose
        Case "PULL"
            hand(1, 1) = shX + 2.4 * u * face: hand(1, 2) = shY + 0.9 * u
            hand(2, 1) = shX + 2# * u * face: hand(2, 2) = shY + 1.1 * u
        Case "CHEER", "JUMP"
            hand(1, 1) = shX - 2.5 * u: hand(1, 2) = shY - 3.4 * u
            hand(2, 1) = shX + 2.5 * u: hand(2, 2) = shY - 3.4 * u
        Case "WAVE"
            hand(1, 1) = shX - 1.4 * u * face: hand(1, 2) = shY + 2.2 * u
            hand(2, 1) = shX + 2.6 * u * face: hand(2, 2) = shY - 3# * u
        Case "POINT"
            hand(1, 1) = shX - 1.4 * u * face: hand(1, 2) = shY + 2.2 * u
            hand(2, 1) = shX + 3.2 * u * face: hand(2, 2) = shY - 0.4 * u
        Case "RUN"
            hand(1, 1) = shX - 1.8 * u * face: hand(1, 2) = shY + 1.2 * u
            hand(2, 1) = shX + 1.9 * u * face: hand(2, 2) = shY + 0.6 * u
        Case "SAD"
            hand(1, 1) = shX - 0.9 * u: hand(1, 2) = shY + 2.6 * u
            hand(2, 1) = shX + 0.9 * u: hand(2, 2) = shY + 2.6 * u
        Case Else
            hand(1, 1) = shX - 1.5 * u: hand(1, 2) = shY + 2.4 * u
            hand(2, 1) = shX + 1.5 * u: hand(2, 2) = shY + 2.4 * u
    End Select
    For k = 1 To 2
        If armsSep Then BeginPart
        Seg s, shX, shY, hand(k, 1), hand(k, 2), 0.85 * u, shirt
        Ov s, hand(k, 1), hand(k, 2), 0.5 * u, 0.5 * u, skin
        If armsSep Then
            Ghost s, shX, shY, hand(k, 1), hand(k, 2), 0.85 * u
            Set pArm(k) = EndPart(s)
        End If
    Next k
    If Not armsSep Then EndPart s

    ' Dau, toc, mat
    BeginPart
    If girl Then Ov s, hx, hy + 0.1 * hr, hr * 1.15, hr * 1.15, hair
    Ov s, hx, hy, hr, hr, skin
    Dome s, hx, hy - 0.525 * hr, hr * 2.1, hr * 1.15, 270, hair
    If girl And Not mExplorer Then Ov s, hx + hr * 0.95 * face, hy - hr * 0.9, hr * 0.32, hr * 0.32, shirt
    If mExplorer Then
        ' Mu tham hiem: vanh, chop, day mu
        Ov s, hx, hy - hr * 0.62, hr * 1.5, hr * 0.24, RGB(176, 141, 87)
        Dome s, hx, hy - hr * 0.98, hr * 1.55, hr * 0.75, 270, RGB(196, 160, 102)
        Seg s, hx - hr * 0.68, hy - hr * 0.7, hx + hr * 0.68, hy - hr * 0.7, hr * 0.16, RGB(93, 64, 55), 0.2
    End If
    ex = hr * 0.31: ey = hy + hr * 0.09
    Ov s, hx - ex + 0.25 * u * face, ey, 0.22 * u, 0.29 * u, RGB(35, 35, 35)
    Ov s, hx + ex + 0.25 * u * face, ey, 0.22 * u, 0.29 * u, RGB(35, 35, 35)
    Ov s, hx - hr * 0.57, hy + hr * 0.43, 0.25 * u, 0.2 * u, RGB(255, 170, 170)
    Ov s, hx + hr * 0.57, hy + hr * 0.43, 0.25 * u, 0.2 * u, RGB(255, 170, 170)
    Select Case pose
        Case "SAD": Dome s, hx + 0.2 * u * face, hy + hr * 0.7, 0.8 * u, 0.3 * u, 270, RGB(120, 40, 40)
        Case "PULL", "RUN": Ov s, hx + 0.25 * u * face, hy + hr * 0.55, 0.28 * u, 0.22 * u, RGB(120, 40, 40)
        Case Else: Dome s, hx + 0.2 * u * face, hy + hr * 0.5, 1# * u, 0.5 * u, 90, RGB(150, 50, 50)
    End Select
    Set pHead = EndPart(s)
    ' Dom sang trong mat (long lanh)
    For k = 1 To 2
        BeginPart
        Ov s, hx + IIf(k = 1, -ex, ex) + 0.32 * u * face, ey - 0.1 * u, 0.09 * u, 0.09 * u, RGB(255, 255, 255)
        Set pSp(k) = EndPart(s)
    Next k
    ' Giot nuoc mat (buon, co hieu ung)
    If mParts And gCharAnim >= 2 And pose = "SAD" Then
        BeginPart
        Set shp = s.Shapes.AddShape(msoShapeTear, hx - ex - 0.3 * u, ey + 0.3 * u, 0.45 * u, 0.45 * u)
        shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(100, 181, 246)
        shp.Rotation = 315
        Keep shp
        Set pTear = EndPart(s)
    End If

    If mParts Then
        ' Hieu ung theo tu the; dl lech nhip giua cac ban cho tu nhien
        dl = (idx Mod 3) * 0.12
        FxTwinkle s, pSp(1), 0.45, 0.2 + (idx Mod 4) * 0.25
        FxTwinkle s, pSp(2), 0.45, 0.2 + (idx Mod 4) * 0.25
        If gCharAnim >= 2 Then
            Select Case pose
                Case "CHEER", "JUMP"
                    FxAll s, 0, -1.1 * u, 0.28, dl
                    FxSwing s, pArm(1), -10, 20, 0.28, dl
                    FxSwing s, pArm(2), 10, -20, 0.28, dl
                    FxTeeter s, pHead, 0.6, dl
                Case "WAVE"
                    FxAll s, 0, -0.3 * u, 0.5, dl
                    If Not pFlag Is Nothing Then FxTeeter s, pFlag, 0.8, dl
                    FxSwing s, pArm(2), -18 * face, 36 * face, 0.3, dl
                    FxTeeter s, pHead, 1.2, dl + 0.3
                Case "POINT"
                    FxAll s, 0, -0.25 * u, 0.6, dl
                    FxSwing s, pArm(2), -6 * face, 12 * face, 0.4, dl
                    FxTeeter s, pHead, 1.2, dl
                Case "RUN"
                    FxAll s, 0, -0.45 * u, 0.18, dl
                    FxSwing s, pLeg(1), -22 * face, 44 * face, 0.36, dl
                    FxSwing s, pLeg(2), 22 * face, -44 * face, 0.36, dl
                    FxSwing s, pArm(1), 25 * face, -50 * face, 0.36, dl
                    FxSwing s, pArm(2), -25 * face, 50 * face, 0.36, dl
                Case "PULL"
                    FxAll s, -0.45 * u * face, 0, 0.35, dl
                    FxSwing s, pLeg(1), -5 * face, 10 * face, 0.35, dl
                    FxSwing s, pLeg(2), 5 * face, -10 * face, 0.35, dl
                    FxTeeter s, pHead, 0.5, dl
                Case "SAD"
                    FxSwing s, pHead, -7, 14, 0.9, dl
                    FxMove s, pTear, 0, 1.6 * u, 1#, dl, False
                Case Else
                    FxAll s, 0, -0.3 * u, 0.5, dl
                    FxSwing s, pArm(1), -6, 12, 0.5, dl
                    FxSwing s, pArm(2), 6, -12, 0.5, dl
                    FxTeeter s, pHead, 1.2, dl + 0.2
            End Select
        Else
            FxTeeter s, pHead, 1.4, 0.3 + dl
        End If
    End If
    Set DrawKid = EndChar(s, nm, hx - hr - 0.6 * u + IIf(lean < 0, lean, 0), hy - hr * 1.1, _
                          2 * hr + 1.2 * u + Abs(lean) + IIf(pose = "POINT" Or pose = "WAVE" Or pose = "RUN", 1.4 * u, 0), yFeet - (hy - hr * 1.1) + 0.2 * u)
End Function

' Hoc sinh vay co doi (tay phai cam can co); rong khoang 0.64 h
Public Function DrawKidFlag(ByVal s As Slide, ByVal x As Single, ByVal yFeet As Single, ByVal h As Single, ByVal shirt As Long, _
                            ByVal idx As Long, Optional ByVal nm As String = "") As Shape
    mFlag = True: mFlagCol = shirt
    Set DrawKidFlag = DrawKid(s, x, yFeet, h, shirt, "WAVE", idx, 1, nm)
    mFlag = False
End Function

' Nha tham hiem nho (Phong thoat hiem, Kho bau, Me cung): mu rong vanh, ba lo
Public Function DrawExplorer(ByVal s As Slide, ByVal x As Single, ByVal yFeet As Single, ByVal h As Single, ByVal pose As String, _
                             ByVal idx As Long, Optional ByVal face As Long = 1, Optional ByVal nm As String = "") As Shape
    mExplorer = True
    Set DrawExplorer = DrawKid(s, x, yFeet, h, RGB(0, 137, 123), pose, idx, face, nm)
    mExplorer = False
End Function

' ---------------------------------------------------------------------------
'  Con vat cho tro mam non (ban 1.9): 0 meo, 1 cun, 2 tho, 3 gau, 4 ga con, 5 ech, 6 heo, 7 voi
'  Ve thanh mot nhom (khong tach bo phan); x, yFeet = giua hai ban chan; h = chieu cao
' ---------------------------------------------------------------------------
Public Function AnimalName(ByVal kind As Long) As String
    Select Case kind Mod 8
        Case 0: AnimalName = TX(U("m\u00e8o"), "cat")
        Case 1: AnimalName = TX(U("c\u00fan"), "dog")
        Case 2: AnimalName = TX(U("th\u1ecf"), "rabbit")
        Case 3: AnimalName = TX(U("g\u1ea5u"), "bear")
        Case 4: AnimalName = TX(U("g\u00e0 con"), "chick")
        Case 5: AnimalName = TX(U("\u1ebfch"), "frog")
        Case 6: AnimalName = TX(U("heo"), "pig")
        Case Else: AnimalName = TX(U("voi"), "elephant")
    End Select
End Function

Public Function DrawAnimal(ByVal s As Slide, ByVal kind As Long, ByVal x As Single, ByVal yFeet As Single, ByVal h As Single, _
                           Optional ByVal nm As String = "") As Shape
    Dim u As Single, col As Long, light As Long, dark As Long, hx As Single, hy As Single, k As Long, shp As Shape, eyeY As Single
    u = h / 10
    kind = kind Mod 8
    Select Case kind
        Case 0: col = RGB(255, 167, 38)
        Case 1: col = RGB(188, 143, 103)
        Case 2: col = RGB(207, 216, 220)
        Case 3: col = RGB(141, 110, 99)
        Case 4: col = RGB(255, 213, 79)
        Case 5: col = RGB(102, 187, 106)
        Case 6: col = RGB(248, 160, 180)
        Case Else: col = RGB(144, 164, 174)
    End Select
    light = Mix(col, RGB(255, 255, 255), 0.55)
    dark = Darker(col, 0.72)
    hx = x: hy = yFeet - 6.4 * u
    BeginChar nm, False
    ' Tai / mau sau dau
    Select Case kind
        Case 0, 6
            For k = -1 To 1 Step 2
                Set shp = s.Shapes.AddShape(msoShapeIsoscelesTriangle, hx + k * 1.55 * u - 0.8 * u, hy - 2.9 * u, 1.6 * u, 1.8 * u)
                shp.Fill.Solid: shp.Fill.ForeColor.RGB = IIf(kind = 0, col, dark)
                shp.Rotation = 18 * k
                Keep shp
            Next k
        Case 1
            For k = -1 To 1 Step 2
                Set shp = Ov(s, hx + k * 2.45 * u, hy + 0.2 * u, 0.85 * u, 1.7 * u, dark)
                shp.Rotation = -15 * k
            Next k
        Case 2
            For k = -1 To 1 Step 2
                Ov s, hx + k * 0.95 * u, hy - 3.3 * u, 0.65 * u, 2# * u, col
                Ov s, hx + k * 0.95 * u, hy - 3.2 * u, 0.32 * u, 1.5 * u, RGB(248, 187, 208)
            Next k
        Case 3
            For k = -1 To 1 Step 2
                Ov s, hx + k * 1.95 * u, hy - 1.9 * u, 0.85 * u, 0.85 * u, col
                Ov s, hx + k * 1.95 * u, hy - 1.9 * u, 0.45 * u, 0.45 * u, light
            Next k
        Case 7
            For k = -1 To 1 Step 2
                Ov s, hx + k * 2.6 * u, hy + 0.1 * u, 1.5 * u, 1.9 * u, dark
            Next k
    End Select
    ' Than, bung, chan
    Ov s, x, yFeet - 2.7 * u, 2.5 * u, 2.6 * u, col
    Ov s, x, yFeet - 2.4 * u, 1.55 * u, 1.8 * u, light
    If kind = 4 Then
        For k = -1 To 1 Step 2
            Set shp = Ov(s, x + k * 2.4 * u, yFeet - 3# * u, 0.6 * u, 1.3 * u, dark)
            shp.Rotation = 25 * k
        Next k
        Ov s, x - 0.9 * u, yFeet - 0.2 * u, 0.7 * u, 0.25 * u, RGB(255, 152, 0)
        Ov s, x + 0.9 * u, yFeet - 0.2 * u, 0.7 * u, 0.25 * u, RGB(255, 152, 0)
    Else
        Ov s, x - 1.2 * u, yFeet - 0.4 * u, 0.85 * u, 0.45 * u, dark
        Ov s, x + 1.2 * u, yFeet - 0.4 * u, 0.85 * u, 0.45 * u, dark
    End If
    ' Dau
    Ov s, hx, hy, 2.4 * u, 2.15 * u, col
    If kind = 4 Then
        Set shp = s.Shapes.AddShape(msoShapeIsoscelesTriangle, hx - 0.4 * u, hy - 2.7 * u, 0.8 * u, 0.8 * u)
        shp.Fill.Solid: shp.Fill.ForeColor.RGB = dark
        Keep shp
    End If
    ' Mat
    eyeY = hy - 0.2 * u
    If kind = 5 Then
        For k = -1 To 1 Step 2
            Ov s, hx + k * 1.2 * u, hy - 1.9 * u, 0.9 * u, 0.9 * u, col
            Ov s, hx + k * 1.2 * u, hy - 1.9 * u, 0.62 * u, 0.62 * u, RGB(255, 255, 255)
            Ov s, hx + k * 1.2 * u, hy - 1.85 * u, 0.32 * u, 0.36 * u, RGB(35, 35, 35)
        Next k
    Else
        For k = -1 To 1 Step 2
            Ov s, hx + k * 0.9 * u, eyeY, 0.3 * u, 0.38 * u, RGB(35, 35, 35)
            Ov s, hx + k * 0.9 * u + 0.1 * u, eyeY - 0.12 * u, 0.1 * u, 0.1 * u, RGB(255, 255, 255)
        Next k
    End If
    ' Ma hong
    Ov s, hx - 1.55 * u, hy + 0.55 * u, 0.4 * u, 0.25 * u, RGB(255, 150, 160)
    Ov s, hx + 1.55 * u, hy + 0.55 * u, 0.4 * u, 0.25 * u, RGB(255, 150, 160)
    ' Mui, mo, voi, mieng
    Select Case kind
        Case 4
            Set shp = s.Shapes.AddShape(msoShapeIsoscelesTriangle, hx - 0.45 * u, hy + 0.2 * u, 0.9 * u, 0.7 * u)
            shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(255, 152, 0)
            shp.Rotation = 180
            Keep shp
        Case 5
            Dome s, hx, hy + 0.7 * u, 2.2 * u, 0.6 * u, 90, RGB(56, 142, 60)
        Case 6
            Ov s, hx, hy + 0.65 * u, 0.95 * u, 0.65 * u, dark
            Ov s, hx - 0.3 * u, hy + 0.65 * u, 0.15 * u, 0.22 * u, Darker(col, 0.5)
            Ov s, hx + 0.3 * u, hy + 0.65 * u, 0.15 * u, 0.22 * u, Darker(col, 0.5)
        Case 7
            Seg s, hx, hy + 0.4 * u, hx + 0.6 * u, hy + 3.1 * u, 0.85 * u, col
        Case 1, 3
            Ov s, hx, hy + 0.75 * u, 1# * u, 0.7 * u, light
            Ov s, hx, hy + 0.45 * u, 0.42 * u, 0.3 * u, RGB(50, 40, 40)
        Case Else
            Ov s, hx, hy + 0.5 * u, 0.3 * u, 0.22 * u, IIf(kind = 2, RGB(240, 98, 146), RGB(120, 60, 60))
            Dome s, hx, hy + 0.95 * u, 0.9 * u, 0.35 * u, 90, RGB(150, 50, 50)
    End Select
    Set shp = EndChar(s, nm)
    shp.Tags.Add "CLG_ANIMAL", CStr(kind)
    Set DrawAnimal = shp
End Function

' Nhieu hoc sinh dung thanh hang; moi bo phan mang tag CLG_KID = nm
Public Function DrawKidRow(ByVal s As Slide, ByVal x0 As Single, ByVal x1 As Single, ByVal yFeet As Single, ByVal h As Single, _
                           ByVal n As Long, ByVal shirt As Long, ByVal pose As String, ByVal face As Long, _
                           ByVal seed As Long, ByVal nm As String) As Shape
    Dim i As Long, arr() As Variant, g As Shape, x As Single, first As Shape
    If n < 1 Then n = 1
    ReDim arr(0 To n - 1)
    mOwner = nm
    For i = 0 To n - 1
        If n = 1 Then x = (x0 + x1) / 2 Else x = x0 + (x1 - x0) * i / (n - 1)
        Set g = DrawKid(s, x, yFeet, h, shirt, pose, seed + i, face)
        arr(i) = g.Name
        If first Is Nothing Then Set first = g
    Next i
    mOwner = ""
    If mParts Then
        Set DrawKidRow = first
        Exit Function
    End If
    If n = 1 Then
        Set g = s.Shapes(CStr(arr(0)))
    Else
        Set g = s.Shapes.Range(arr).Group
    End If
    g.Name = nm
    g.Tags.Add "CLG_CHAR", "1"
    g.Tags.Add "CLG_KID", nm
    Set DrawKidRow = g
End Function

' ---------------------------------------------------------------------------
'  Thao tac ca nhan vat (moi bo phan cung tag CLG_KID) luc tao slide
' ---------------------------------------------------------------------------
Public Sub KidTag(ByVal s As Slide, ByVal owner As String, ByVal key As String, ByVal v As String)
    Dim shp As Shape
    For Each shp In s.Shapes
        If shp.Tags("CLG_KID") = owner Then shp.Tags.Add key, v
    Next shp
End Sub

Public Sub KidShow(ByVal s As Slide, ByVal owner As String, ByVal onOff As Boolean)
    Dim shp As Shape
    For Each shp In s.Shapes
        If shp.Tags("CLG_KID") = owner Then shp.Visible = IIf(onOff, msoTrue, msoFalse)
    Next shp
End Sub

' Dua moc (khung an hoac nhom) toi (newLeft, newTop), cac bo phan di theo
Public Sub KidPlace(ByVal s As Slide, ByVal anchor As Shape, ByVal newLeft As Single, ByVal newTop As Single)
    Dim shp As Shape, dx As Single, dy As Single, own As String
    dx = newLeft - anchor.Left: dy = newTop - anchor.Top
    own = anchor.Tags("CLG_KID")
    If Len(own) = 0 Then
        anchor.Left = newLeft: anchor.Top = newTop
        Exit Sub
    End If
    For Each shp In s.Shapes
        If shp.Tags("CLG_KID") = own Then
            shp.Left = shp.Left + dx
            shp.Top = shp.Top + dy
        End If
    Next shp
End Sub

' ---------------------------------------------------------------------------
'  Linh vat Cu Meo
' ---------------------------------------------------------------------------
Public Function DrawOwl(ByVal s As Slide, ByVal x As Single, ByVal yFeet As Single, ByVal h As Single, Optional ByVal nm As String = "") As Shape
    Dim u As Single, col As Long, shp As Shape, k As Long, pW(1 To 2) As Shape, pSp(1 To 2) As Shape
    u = h / 10
    col = RGB(121, 85, 72)
    BeginChar nm
    ' Canh (bo phan rieng, tam xoay o vai nho doan an doi xung)
    For k = 1 To 2
        BeginPart
        Ov s, x + IIf(k = 1, -3.1, 3.1) * u, yFeet - 3.2 * u, 0.75 * u, 1.8 * u, Darker(col, 0.75)
        If mParts Then
            Set shp = Ov(s, x + IIf(k = 1, -3.1, 3.1) * u, yFeet - 6.8 * u, 0.75 * u, 1.8 * u, col)
            shp.Fill.Visible = msoFalse
        End If
        Set pW(k) = EndPart(s)
    Next k
    BeginPart
    For k = -1 To 1 Step 2
        Set shp = s.Shapes.AddShape(msoShapeIsoscelesTriangle, x + k * 2.4 * u - 0.7 * u, yFeet - 9.6 * u, 1.4 * u, 2.4 * u)
        shp.Fill.Solid: shp.Fill.ForeColor.RGB = col
        shp.Rotation = IIf(k < 0, 340, 20)
        Keep shp
    Next k
    Ov s, x, yFeet - 4# * u, 3# * u, 4# * u, col
    Ov s, x, yFeet - 2.8 * u, 2# * u, 2.3 * u, RGB(255, 236, 179)
    For k = -1 To 1 Step 2
        Ov s, x + k * 1.3 * u, yFeet - 6.3 * u, 1.1 * u, 1.1 * u, RGB(255, 255, 255)
        Ov s, x + k * 1.3 * u, yFeet - 6.3 * u, 0.5 * u, 0.5 * u, RGB(35, 35, 35)
    Next k
    Set shp = s.Shapes.AddShape(msoShapeIsoscelesTriangle, x - 0.4 * u, yFeet - 5.3 * u, 0.8 * u, 0.8 * u)
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(255, 152, 0)
    shp.Rotation = 180
    Keep shp
    Ov s, x - 1# * u, yFeet - 0.1 * u, 0.7 * u, 0.3 * u, RGB(255, 152, 0)
    Ov s, x + 1# * u, yFeet - 0.1 * u, 0.7 * u, 0.3 * u, RGB(255, 152, 0)
    ' Mu tot nghiep
    Set shp = s.Shapes.AddShape(msoShapeDiamond, x - 2.6 * u, yFeet - 9.4 * u, 5.2 * u, 1.6 * u)
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(40, 40, 60)
    Keep shp
    EndPart s
    For k = 1 To 2
        BeginPart
        Ov s, x + IIf(k = 1, -1.1, 1.5) * u, yFeet - 6.55 * u, 0.17 * u, 0.17 * u, RGB(255, 255, 255)
        Set pSp(k) = EndPart(s)
    Next k
    If mParts Then
        FxTwinkle s, pSp(1), 0.45, 0.3
        FxTwinkle s, pSp(2), 0.45, 0.3
        If gCharAnim >= 2 Then
            FxAll s, 0, -0.35 * u, 0.5, 0
            FxSwing s, pW(1), 0, 25, 0.25, 0
            FxSwing s, pW(2), 0, -25, 0.25, 0
        End If
    End If
    Set DrawOwl = EndChar(s, nm, x - 3.9 * u, yFeet - 9.8 * u, 7.8 * u, 9.8 * u)
End Function

' Cup chien thang
Public Function DrawCup(ByVal s As Slide, ByVal x As Single, ByVal yBase As Single, ByVal h As Single, Optional ByVal nm As String = "") As Shape
    Dim u As Single, gold As Long, shp As Shape
    u = h / 10
    gold = RGB(255, 193, 7)
    BeginChar nm, False
    Ov s, x - 3# * u, yBase - 7.2 * u, 1.3 * u, 1.5 * u, Darker(gold, 0.85)
    Ov s, x + 3# * u, yBase - 7.2 * u, 1.3 * u, 1.5 * u, Darker(gold, 0.85)
    Set shp = s.Shapes.AddShape(msoShapeTrapezoid, x - 3# * u, yBase - 9# * u, 6# * u, 4.6 * u)
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = gold
    shp.Rotation = 180
    Keep shp
    Set shp = s.Shapes.AddShape(msoShapeRectangle, x - 0.5 * u, yBase - 4.6 * u, 1# * u, 2.4 * u)
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = Darker(gold, 0.85)
    Keep shp
    Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, x - 2.2 * u, yBase - 2.3 * u, 4.4 * u, 2.3 * u)
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(121, 85, 72)
    Keep shp
    Set shp = s.Shapes.AddShape(msoShape5pointStar, x - 1# * u, yBase - 8.4 * u, 2# * u, 2# * u)
    shp.Fill.Solid: shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    Keep shp
    Set DrawCup = EndChar(s, nm)
End Function

' ---------------------------------------------------------------------------
'  Slide bang mau nhan vat (nut trong hop Tuy chinh)
' ---------------------------------------------------------------------------
Public Sub InsertCharacterSheet()
    Dim s As Slide, poses As Variant, i As Long, h As Single, th As ThemeT, idx As Long, lbl As Variant
    ReadSlideSize
    th = GetTheme(U("T\u1ed1i gi\u1ea3n"))
    gFlatFill = th.Flat
    gCharMix = True
    gCharTeen = False
    gCharAnim = 2
    gCharNoParts = False
    idx = ActivePresentation.Slides.Count + 1
    On Error Resume Next
    idx = ActiveWindow.View.Slide.SlideIndex + 1
    On Error GoTo 0
    Set s = NewBlankSlide(idx)
    SetBg s, RGB(250, 250, 252)
    AddLabel s, SW * 0.02, SH * 0.01, SW * 0.96, SH * 0.07, U("B\u1ea3ng m\u1eabu nh\u00e2n v\u1eadt (c\u00f3 th\u1ec3 x\u00f3a slide n\u00e0y)"), FS(20), th.Primary, th, True, ppAlignLeft
    h = SH * 0.3
    For i = 0 To 7
        DrawKid s, SW * (0.07 + i * 0.12), SH * 0.42, h, TeamColor(i \ 2), "STAND", i
    Next i
    poses = Array("STAND", "WAVE", "CHEER", "JUMP", "SAD", "PULL", "POINT", "RUN")
    lbl = Array(U("\u0111\u1ee9ng"), U("v\u1eaby"), U("m\u1eebng"), U("nh\u1ea3y"), U("bu\u1ed3n"), U("k\u00e9o"), U("ch\u1ec9"), U("ch\u1ea1y"))
    For i = 0 To 7
        DrawKid s, SW * (0.06 + i * 0.095), SH * 0.86, h, TeamColor(4 + (i Mod 2)), CStr(poses(i)), i, 1
        AddLabel s, SW * (0.06 + i * 0.095) - SW * 0.045, SH * 0.88, SW * 0.09, SH * 0.06, CStr(lbl(i)), FS(12), th.Text, th, False
    Next i
    DrawOwl s, SW * 0.88, SH * 0.86, h
    DrawCup s, SW * 0.96, SH * 0.42, SH * 0.16
    ' Trang 2 (ban 1.9): con vat mam non va nha tham hiem
    Set s = NewBlankSlide(idx + 1)
    SetBg s, RGB(250, 250, 252)
    AddLabel s, SW * 0.02, SH * 0.01, SW * 0.96, SH * 0.07, U("Con v\u1eadt (tr\u00f2 m\u1ea7m non) v\u00e0 nh\u00e0 th\u00e1m hi\u1ec3m (Ph\u00f2ng tho\u00e1t hi\u1ec3m, Kho b\u00e1u, M\u00ea cung)"), FS(20), th.Primary, th, True, ppAlignLeft
    For i = 0 To 7
        DrawAnimal s, i, SW * (0.07 + i * 0.12), SH * 0.44, h
        AddLabel s, SW * (0.07 + i * 0.12) - SW * 0.05, SH * 0.45, SW * 0.1, SH * 0.06, AnimalName(i), FS(14), th.Text, th, False
    Next i
    poses = Array("STAND", "WAVE", "POINT", "RUN", "CHEER", "SAD")
    For i = 0 To 5
        DrawExplorer s, SW * (0.1 + i * 0.15), SH * 0.9, h, CStr(poses(i)), i, 1
    Next i
    gCharAnim = 0
    On Error Resume Next
    ActiveWindow.View.GotoSlide s.SlideIndex
End Sub

' ---------------------------------------------------------------------------
'  Ban 3.5: loi khen co nhan vat de thuong (thay dai bang chi co chu)
'  big = False: nho, o goc tren; True: o giua slide (Dung het, Ghep xong)
'  Nhom tra ve co tag CLG_CHEER = 1: phan chay cho nhom nhun nhay khi hien ra
' ---------------------------------------------------------------------------
Public Function CheerWord() As String
    CheerWord = PraiseText("")
    If Len(CheerWord) > 0 Then Exit Function
    Select Case Int(Rnd() * 5)
        Case 0: CheerWord = TX(U("Gi\u1ecfi qu\u00e1!"), U("Great job!"))
        Case 1: CheerWord = TX(U("Tuy\u1ec7t v\u1eddi!"), U("Excellent!"))
        Case 2: CheerWord = TX(U("\u0110\u00fang r\u1ed3i! Hoan h\u00f4!"), U("Correct! Hooray!"))
        Case 3: CheerWord = TX(U("Xu\u1ea5t s\u1eafc!"), U("Awesome!"))
        Case Else: CheerWord = TX(U("B\u00e9 gi\u1ecfi l\u1eafm!"), U("Well done!"))
    End Select
End Function

Public Function AddCheer(ByVal s As Slide, ByRef th As ThemeT, ByVal text As String, Optional ByVal big As Boolean = False) As Shape
    Dim arr() As Variant, n As Long, k As Long, ch As Shape, bub As Shape, st As Shape, card As Shape
    Dim h As Single, cx As Single, yF As Single, bx As Single, by As Single, bw As Single, bh As Single
    Dim sz As Single, keepParts As Boolean, g As Shape, fsMax As Single
    If Len(text) = 0 Then text = CheerWord()
    ReDim arr(0 To 5)
    If big Then
        Set card = s.Shapes.AddShape(msoShapeRoundedRectangle, SW * 0.17, SH * 0.2, SW * 0.66, SH * 0.54)
        card.Fill.Solid: card.Fill.ForeColor.RGB = RGB(255, 248, 225)
        card.Line.Visible = msoTrue: card.Line.ForeColor.RGB = RGB(255, 193, 7): card.Line.Weight = 5
        On Error Resume Next
        card.Adjustments(1) = 0.12
        On Error GoTo 0
        card.Name = UniqName("CLG_CheerCard")
        arr(n) = card.Name: n = n + 1
        h = SH * 0.44: cx = SW * 0.3: yF = SH * 0.71
        bx = SW * 0.41: by = SH * 0.25: bw = SW * 0.38: bh = SH * 0.27
        sz = SH * 0.08: fsMax = FS(40)
    Else
        h = SH * 0.17: cx = SW * 0.355: yF = SH * 0.19
        bx = SW * 0.4: by = SH * 0.012: bw = SW * 0.3: bh = SH * 0.1
        sz = SH * 0.045: fsMax = FS(26)
    End If
    ' Nhan vat ve thanh mot nhom (khong tach bo phan, khong hieu ung rieng)
    keepParts = gCharNoParts
    gCharNoParts = True
    If GameLevel(gGame) = "MN" Then
        Set ch = DrawAnimal(s, Int(Rnd() * 8), cx, yF, h * 0.85)
    Else
        Set ch = DrawKid(s, cx, yF, h, th.Accent, "CHEER", Int(Rnd() * 4), 1)
    End If
    gCharNoParts = keepParts
    ch.Name = UniqName("CLG_CheerChar")
    arr(n) = ch.Name: n = n + 1
    Set bub = AddBubble(s, bx, by, bw, bh, text, th, UniqName("CLG_CheerSay"), 0.08)
    With bub.TextFrame.TextRange.Font
        .Bold = msoTrue
        .Color.RGB = th.Primary
        .Size = FitFont(text, bw * 0.88, bh * 0.8, fsMax, 12)
    End With
    arr(n) = bub.Name: n = n + 1
    For k = 0 To 1
        If k = 0 Then
            Set st = s.Shapes.AddShape(msoShape5pointStar, bx + bw - sz * 0.8, by + bh * 0.05, sz, sz)
        Else
            Set st = s.Shapes.AddShape(msoShape5pointStar, bx + bw - sz * 1.9, by + bh + sz * 0.15, sz * 0.75, sz * 0.75)
        End If
        st.Fill.Solid: st.Fill.ForeColor.RGB = RGB(255, 193, 7)
        st.Line.Visible = msoTrue: st.Line.ForeColor.RGB = RGB(255, 255, 255): st.Line.Weight = 1.5
        st.Rotation = IIf(k = 0, 15, -12)
        st.Name = UniqName("CLG_CheerStar")
        arr(n) = st.Name: n = n + 1
    Next k
    ReDim Preserve arr(0 To n - 1)
    Set g = s.Shapes.Range(arr).Group
    g.Tags.Add "CLG_CHEER", "1"
    g.ZOrder msoBringToFront
    Set AddCheer = g
End Function
