Attribute VB_Name = "CLG_Runtime"
' ===========================================================================
'  Tro choi lop hoc - Module chay khi trinh chieu
'  Add-in tu chen module nay vao bai giang khi tao tro co macro (Vong quay,
'  Bang diem, Boc tham, Dua ve dich).
'  Bai giang can luu dang .pptm va bat macro.
' ===========================================================================
Option Explicit

Private Type POINTAPI
    x As Long
    y As Long
End Type

Private Type RECTAPI
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

#If VBA7 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hwnd As LongPtr, lpRect As RECTAPI) As Long
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private mHideTimer As LongPtr
#Else
Private Declare Function SetTimer Lib "user32" (ByVal hwnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hwnd As Long, ByVal nIDEvent As Long) As Long
Private mHideTimer As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare Function GetClientRect Lib "user32" (ByVal hwnd As Long, lpRect As RECTAPI) As Long
#End If

Private mHide As Collection    ' hinh cho an: Array(slide, ten, thoi diem)

' Cua so dang nam duoi con tro (cua so trinh chieu) va khung cua no theo pixel man hinh
#If Win64 Then
Private Declare PtrSafe Function WindowFromPoint Lib "user32" (ByVal ptPacked As LongLong) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, lpRect As RECTAPI) As Long
#ElseIf VBA7 Then
Private Declare PtrSafe Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, lpRect As RECTAPI) As Long
#Else
Private Declare Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECTAPI) As Long
#End If

' O noi (UserForm CLG_DragForm) chay theo chuot khi keo: Windows di chuyen cua so rat muot,
' khong bat PowerPoint ve lai slide moi lan chuot nhich
#If VBA7 Then
Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function GetWindowLongA Lib "user32" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function SetWindowLongA Lib "user32" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare PtrSafe Function SetLayeredWindowAttributes Lib "user32" (ByVal hwnd As LongPtr, ByVal crKey As Long, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function GetAncestor Lib "user32" (ByVal hwnd As LongPtr, ByVal gaFlags As Long) As LongPtr
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function CreateRoundRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, ByVal w As Long, ByVal h As Long) As LongPtr
Private Declare PtrSafe Function SetWindowRgn Lib "user32" (ByVal hwnd As LongPtr, ByVal hRgn As LongPtr, ByVal bRedraw As Long) As Long
Private mOvHwnd As LongPtr
Private mShowHwnd As LongPtr
#Else
Private Declare Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function GetWindowLongA Lib "user32" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLongA Lib "user32" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare Function SetLayeredWindowAttributes Lib "user32" (ByVal hwnd As Long, ByVal crKey As Long, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
Private Declare Function GetAncestor Lib "user32" (ByVal hwnd As Long, ByVal gaFlags As Long) As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function CreateRoundRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, ByVal w As Long, ByVal h As Long) As Long
Private Declare Function SetWindowRgn Lib "user32" (ByVal hwnd As Long, ByVal hRgn As Long, ByVal bRedraw As Long) As Long
Private mOvHwnd As Long
Private mShowHwnd As Long
#End If
Private mOv As Object
Private mClockRun As Boolean        ' dong ho dem nguoc dang chay (Cong cu lop hoc)
Private mOvX As Long, mOvY As Long
Private Const RING As Long = 7             ' do day vien quanh muc dang keo (pixel)
Private Const RING_COLOR As Long = 9187850 ' xanh dam RGB(10, 50, 140)
Private Const LIFT As Long = 6           ' muc dang keo nho len them moi ben (pixel)

' Keo tha
Private mDragging As Boolean
Private mLastDrop As Double

' Phai khop voi SPIN_SECONDS trong add-in (modGamesB)
Private Const SPIN_SECONDS As Double = 10#

Private mLastSpin As Double

Private Function Wrap360(ByVal a As Double) As Double
    Wrap360 = a - 360 * Int(a / 360)
End Function

' Vong quay may man: bam nut QUAY
' Hieu ung xoay do PowerPoint tu chay (Spin, so vong tron). Macro nay chi:
'  1) chon ngau nhien mot o,
'  2) dat goc xuat phat cua vong quay de khi quay xong kim chi dung o do,
'  3) ghi ten o vao khung ket qua (khung dang an, se hien khi quay xong).
Public Sub CLG_QuayVong(shp As Shape)
    Dim sld As Object, wheel As Shape, res As Shape
    Dim n As Long, target As Long, items As Variant, seg As Double, jitter As Double

    On Error GoTo done
    ' Bam lai khi dang quay: giu nguyen ket qua dang quay
    If mLastSpin > 0 Then
        If Abs(Timer - mLastSpin) < SPIN_SECONDS + 0.5 Then Exit Sub
    End If
    Set sld = shp.Parent
    Set wheel = sld.Shapes("CLG_WHEEL")
    Set res = sld.Shapes("CLG_RESULT")
    n = CLng(Val(sld.Tags("CLG_N")))
    items = Split(sld.Tags("CLG_ITEMS"), ChrW(&H241F))
    If n < 1 Then GoTo done

    Randomize
    target = Int(Rnd() * n)
    seg = 360# / n
    jitter = (Rnd() - 0.5) * seg * 0.6          ' lech nhe trong o cho tu nhien
    ' O i nam o goc -90 + (i + 0.5) * seg; xoay R de o target len dinh (kim chi)
    wheel.Rotation = Wrap360(-((target + 0.5) * seg + jitter))
    If target <= UBound(items) Then res.TextFrame.TextRange.Text = items(target)
    mLastSpin = Timer
done:
End Sub

' Bang diem: cong / tru / dat lai
Public Sub CLG_CongDiem(shp As Shape)
    ChangeScore shp, 1
End Sub

Public Sub CLG_TruDiem(shp As Shape)
    ChangeScore shp, -1
End Sub

Private Sub ChangeScore(ByVal shp As Shape, ByVal sign As Long)
    Dim sld As Object, idx As String, sc As Shape, stp As Double, v As Double
    On Error Resume Next
    Set sld = shp.Parent
    idx = Mid$(shp.Name, InStrRev(shp.Name, "_") + 1)
    Set sc = sld.Shapes("CLG_SCORE_" & idx)
    If sc Is Nothing Then Exit Sub
    stp = Val(sld.Tags("CLG_STEP"))
    If stp = 0 Then stp = 1
    v = Val(sc.TextFrame.TextRange.Text) + sign * stp
    sc.TextFrame.TextRange.Text = CStr(v)
    UpdateCrowns sld
End Sub

' ---------------------------------------------------------------------------
'  Bang chon (Hop qua, Hai qua, Bang o diem): danh dau o da mo roi sang cau hoi
' ---------------------------------------------------------------------------
Public Sub CLG_MoO(shp As Shape)
    Dim sld As Object, i As String, gid As String, s As Object, tgt As Object
    On Error Resume Next
    Set sld = SlideShowWindows(1).View.Slide
    If sld Is Nothing Then Set sld = shp.Parent
    i = shp.Tags("CLG_TILE")
    If Len(i) = 0 Then Exit Sub
    sld.Shapes("CLG_DONE_" & i).Visible = msoTrue
    TileCount sld
    ' Tim slide cau hoi cung tro (khong phu thuoc SlideID khi bai duoc chep sang file khac)
    gid = sld.Tags("CLG_ID")
    For Each s In ActivePresentation.Slides
        If s.Tags("CLG_ID") = gid And s.Tags("CLG_TILEQ") = i Then
            Set tgt = s
            Exit For
        End If
    Next s
    If tgt Is Nothing Then Set tgt = ActivePresentation.Slides.FindBySlideID(CLng(Val(shp.Tags("CLG_GOTO"))))
    If Not tgt Is Nothing Then SlideShowWindows(1).View.GotoSlide tgt.SlideIndex
End Sub

Public Sub CLG_MoLai(shp As Shape)
    Dim sld As Object, s As Object
    On Error Resume Next
    Set sld = SlideShowWindows(1).View.Slide
    If sld Is Nothing Then Set sld = shp.Parent
    For Each s In sld.Shapes
        If Left$(s.Name, 9) = "CLG_DONE_" Then s.Visible = msoFalse
    Next s
    TileCount sld
End Sub

Private Sub TileCount(ByVal sld As Object)
    Dim s As Object, n As Long, d As Long, t As String
    On Error Resume Next
    For Each s In sld.Shapes
        If Left$(s.Name, 9) = "CLG_DONE_" Then
            n = n + 1
            If s.Visible = msoTrue Then d = d + 1
        End If
    Next s
    t = sld.Tags("CLG_TXT_LEFT")
    If Len(t) > 0 Then sld.Shapes("CLG_LEFT").TextFrame.TextRange.Text = Replace(t, "#", CStr(n - d))
End Sub

' Vuong mien hien tren (cac) doi co diem cao nhat, khi diem lon hon 0
Private Sub UpdateCrowns(ByVal sld As Object)
    Dim s As Object, mx As Double, has As Boolean, v As Double, idx As String
    On Error Resume Next
    For Each s In sld.Shapes
        If Left$(s.Name, 10) = "CLG_SCORE_" Then
            v = Val(s.TextFrame.TextRange.Text)
            If (Not has) Or v > mx Then mx = v
            has = True
        End If
    Next s
    For Each s In sld.Shapes
        If Left$(s.Name, 10) = "CLG_CROWN_" Then
            idx = Mid$(s.Name, 11)
            v = Val(sld.Shapes("CLG_SCORE_" & idx).TextFrame.TextRange.Text)
            If has And mx > 0 And v = mx Then s.Visible = msoTrue Else s.Visible = msoFalse
        End If
    Next s
End Sub

Public Sub CLG_DatLai(shp As Shape)
    Dim sld As Object, s As Shape
    On Error Resume Next
    Set sld = shp.Parent
    For Each s In sld.Shapes
        If Left$(s.Name, 10) = "CLG_SCORE_" Then s.TextFrame.TextRange.Text = "0"
    Next s
    UpdateCrowns sld
End Sub

' ---------------------------------------------------------------------------
'  Boc tham: chon ngau nhien mot la tham (mac dinh khong trung)
' ---------------------------------------------------------------------------
Public Sub CLG_BocTham(shp As Shape)
    Dim sld As Object, items As Variant, parts As Variant, remain As String
    Dim k As Long, i As Long, idx As Long, cnt As Long, n As Long, nLeft As Long
    Dim res As Shape, lst As Shape, txt As String

    On Error GoTo done
    Set sld = shp.Parent
    items = Split(sld.Tags("CLG_ITEMS"), ChrW(&H241F))
    n = UBound(items) + 1
    Set res = sld.Shapes("CLG_RESULT")
    Set lst = sld.Shapes("CLG_PICKED")
    Randomize
    If sld.Tags("CLG_REPEAT") = "1" Then
        idx = Int(Rnd() * n)
        nLeft = n
    Else
        remain = sld.Tags("CLG_REMAIN")
        If Len(remain) = 0 Then
            res.TextFrame.TextRange.Text = sld.Tags("CLG_TXT_EMPTY")
            GoTo done
        End If
        parts = Split(remain, ",")
        k = Int(Rnd() * (UBound(parts) + 1))
        idx = CLng(parts(k))
        remain = ""
        For i = 0 To UBound(parts)
            If i <> k Then
                If Len(remain) > 0 Then remain = remain & ","
                remain = remain & parts(i)
            End If
        Next i
        sld.Tags.Add "CLG_REMAIN", remain
        nLeft = UBound(parts)
    End If
    res.TextFrame.TextRange.Text = items(idx)
    cnt = CLng(Val(sld.Tags("CLG_COUNT"))) + 1
    sld.Tags.Add "CLG_COUNT", CStr(cnt)
    txt = lst.TextFrame.TextRange.Text
    If cnt = 1 Or Len(txt) = 0 Then
        txt = cnt & ". " & items(idx)
    Else
        txt = txt & vbCr & cnt & ". " & items(idx)
    End If
    lst.TextFrame.TextRange.Text = txt
    sld.Shapes("CLG_LEFT").TextFrame.TextRange.Text = sld.Tags("CLG_TXT_LEFT") & nLeft & "/" & n
done:
End Sub

Public Sub CLG_BocThamLai(shp As Shape)
    Dim sld As Object, n As Long, i As Long, s As String
    On Error Resume Next
    Set sld = shp.Parent
    n = CLng(Val(sld.Tags("CLG_N")))
    For i = 0 To n - 1
        If i > 0 Then s = s & ","
        s = s & i
    Next i
    sld.Tags.Add "CLG_REMAIN", s
    sld.Tags.Add "CLG_COUNT", "0"
    sld.Shapes("CLG_RESULT").TextFrame.TextRange.Text = "?"
    sld.Shapes("CLG_PICKED").TextFrame.TextRange.Text = ""
    sld.Shapes("CLG_LEFT").TextFrame.TextRange.Text = sld.Tags("CLG_TXT_LEFT") & n & "/" & n
End Sub

' ---------------------------------------------------------------------------
'  Dua ve dich: tien / lui mot buoc, dat lai
' ---------------------------------------------------------------------------
Public Sub CLG_DuaTien(shp As Shape)
    MoveRacer shp, 1
End Sub

Public Sub CLG_DuaLui(shp As Shape)
    MoveRacer shp, -1
End Sub

Private Sub MoveRacer(ByVal shp As Shape, ByVal delta As Long)
    Dim sld As Object, idx As String, tok As Shape, win As Shape, names As Variant
    Dim p As Long, steps As Long, x0 As Double, x1 As Double, a As Double, b As Double, f As Long, parts As Collection

    On Error GoTo done
    Set sld = shp.Parent
    idx = Mid$(shp.Name, InStrRev(shp.Name, "_") + 1)
    Set tok = sld.Shapes("CLG_TOKEN_" & idx)
    steps = CLng(Val(sld.Tags("CLG_STEPS")))
    If steps < 1 Then steps = 10
    x0 = Val(sld.Tags("CLG_X0"))
    x1 = Val(sld.Tags("CLG_X1"))
    p = CLng(Val(sld.Tags("CLG_P_" & idx))) + delta
    If p < 0 Then p = 0
    If p > steps Then p = steps
    sld.Tags.Add "CLG_P_" & idx, CStr(p)
    a = tok.Left
    b = x0 + (x1 - x0) * p / steps
    Set parts = KidParts(sld, tok)
    ' Truot nhe toi vi tri moi
    For f = 1 To 8
        KidMoveTo parts, tok, a + (b - a) * f / 8, tok.Top
        DoEvents
        Sleep 15
    Next f
    KidMoveTo parts, tok, b, tok.Top
    If p = steps Then
        Set win = sld.Shapes("CLG_WIN")
        If sld.Tags("CLG_WON") <> "1" Then
            sld.Tags.Add "CLG_WON", "1"
            names = Split(sld.Tags("CLG_ITEMS"), ChrW(&H241F))
            If CLng(idx) - 1 <= UBound(names) Then
                win.TextFrame.TextRange.Text = names(CLng(idx) - 1) & sld.Tags("CLG_TXT_WIN")
            End If
            ShowTemp sld, "CLG_WIN", 5
        End If
    End If
done:
End Sub

Public Sub CLG_DuaLai(shp As Shape)
    Dim sld As Object, n As Long, i As Long, tok As Object
    On Error Resume Next
    Set sld = shp.Parent
    n = CLng(Val(sld.Tags("CLG_N")))
    For i = 1 To n
        Set tok = sld.Shapes("CLG_TOKEN_" & i)
        KidMoveTo KidParts(sld, tok), tok, Val(sld.Tags("CLG_X0")), tok.Top
        sld.Tags.Add "CLG_P_" & i, "0"
    Next i
    sld.Tags.Add "CLG_WON", ""
    sld.Shapes("CLG_WIN").Visible = msoFalse
End Sub

' ===========================================================================
'  KEO THA
'  The keo duoc: tag CLG_DRAG=1, CLG_ANS=<ma vung dung>, CLG_X0/CLG_Y0 (vi tri goc x100),
'                CLG_OKSHAPE=<ten hinh hien ra khi dung> (khong bat buoc)
'  Vung tha:     tag CLG_ZONE=<ma vung>
'  Slide:        tag CLG_DROPMODE = BACK (tha sai tra ve ngay) | STAY (cham khi bam Kiem tra)
' ===========================================================================
Private Function MouseDown() As Boolean
    MouseDown = (GetAsyncKeyState(1) And &H8000) <> 0
End Function

Private Function RightDown() As Boolean
    RightDown = (GetAsyncKeyState(2) And &H8000) <> 0
End Function

' Khung pixel man hinh cua cua so trinh chieu nam duoi diem pt
Private Function RectAt(pt As POINTAPI, r As RECTAPI) As Boolean
#If Win64 Then
    Dim h As LongPtr
    h = WindowFromPoint(CLngLng(pt.y) * 4294967296^ + (CLngLng(pt.x) And 4294967295^))
#ElseIf VBA7 Then
    Dim h As LongPtr
    h = WindowFromPoint(pt.x, pt.y)
#Else
    Dim h As Long
    h = WindowFromPoint(pt.x, pt.y)
#End If
    If h = 0 Then Exit Function
    mShowHwnd = GetAncestor(h, 2)    ' GA_ROOT: cua so trinh chieu
    GetWindowRect h, r
    RectAt = (r.Right - r.Left > 0 And r.Bottom - r.Top > 0)
End Function

' Anh xa man hinh -> slide: diem slide = (pixel - goc) / ti le.
' Slide duoc ve giua cua so, giu ti le (co the co vien den hai ben).
Private Function SlideMap(ByVal sld As Object, ByRef ox As Double, ByRef oy As Double, ByRef sc As Double) As Boolean
    Dim pt As POINTAPI, r As RECTAPI, w As Double, h As Double, sw As Double, sh As Double
    On Error GoTo fail
    sw = sld.Parent.PageSetup.SlideWidth
    sh = sld.Parent.PageSetup.SlideHeight
    GetCursorPos pt
    If Not RectAt(pt, r) Then Exit Function
    w = r.Right - r.Left
    h = r.Bottom - r.Top
    If w / sw < h / sh Then sc = w / sw Else sc = h / sh
    ox = r.Left + (w - sw * sc) / 2
    oy = r.Top + (h - sh * sc) / 2
    SlideMap = (sc > 0)
fail:
End Function

Private Function ZoneAt(ByVal sld As Object, ByVal x As Double, ByVal y As Double) As Object
    Dim z As Object
    For Each z In sld.Shapes
        If Len(z.Tags("CLG_ZONE")) > 0 Then
            If x >= z.Left And x <= z.Left + z.Width And y >= z.Top And y <= z.Top + z.Height Then
                Set ZoneAt = z
                Exit Function
            End If
        End If
    Next z
End Function

Private Sub GlowZone(ByVal z As Object, ByVal onOff As Boolean)
    On Error Resume Next
    If z Is Nothing Then Exit Sub
    If onOff Then
        z.Tags.Add "CLG_LW", CStr(CLng(z.Line.Weight * 100))
        z.Line.Weight = 6
    ElseIf Len(z.Tags("CLG_LW")) > 0 Then
        z.Line.Weight = Val(z.Tags("CLG_LW")) / 100
    End If
End Sub

' Truot muot toi vi tri moi
Private Sub SlideTo(ByVal shp As Object, ByVal x As Double, ByVal y As Double)
    Dim a As Double, b As Double, f As Long
    a = shp.Left: b = shp.Top
    For f = 1 To 10
        shp.Left = a + (x - a) * f / 10
        shp.Top = b + (y - b) * f / 10
        DoEvents
        Sleep 12
    Next f
End Sub

Private Sub Shake(ByVal shp As Object)
    Dim x As Double, f As Long
    If shp Is Nothing Then Exit Sub
    x = shp.Left
    For f = 1 To 6
        shp.Left = x + IIf(f Mod 2 = 0, -7, 7)
        DoEvents
        Sleep 30
    Next f
    shp.Left = x
End Sub

Private Sub BackHome(ByVal shp As Object)
    If Len(shp.Tags("CLG_X0")) = 0 Then Exit Sub
    SlideTo shp, Val(shp.Tags("CLG_X0")) / 100, Val(shp.Tags("CLG_Y0")) / 100
End Sub

Private Sub MarkCorrect(ByVal sld As Object, ByVal shp As Object, ByVal z As Object)
    Dim okName As String
    Dim nm As Variant
    okName = shp.Tags("CLG_OKSHAPE")
    shp.Tags.Add "CLG_DONEITEM", "1"
    ' Ban 3.2: hieu ung rieng cua o tha (thu an, bong vao ro)
    If Not z Is Nothing Then
        Select Case z.Tags("CLG_ONOK")
            Case "EAT": FxEat sld, shp, z
            Case "HOOP": FxHoop sld, shp, z
        End Select
    End If
    If Len(okName) > 0 Then
        ' Co the la nhieu hinh, ngan bang | (Noi cap: duong noi + o ben phai)
        For Each nm In Split(okName, "|")
            If sld.Shapes(CStr(nm)).Tags("CLG_CHEER") = "1" Then
                ShowCheer sld, CStr(nm)
            Else
                sld.Shapes(CStr(nm)).Visible = msoTrue
            End If
        Next nm
        If shp.Tags("CLG_OKKEEP") = "1" Then
            shp.Visible = msoTrue
            BackHome shp
        ElseIf shp.Tags("CLG_OKKEEP") = "2" And Not z Is Nothing Then
            ' Ban 3.3 (Truc thoi gian): the nam gon vao moc, hien nam that
            shp.Visible = msoTrue
            SlideTo shp, z.Left + (z.Width - shp.Width) / 2, z.Top + (z.Height - shp.Height) / 2
            Occupy shp, z
        Else
            shp.Visible = msoFalse
        End If
    ElseIf Not z Is Nothing Then
        SlideTo shp, z.Left + (z.Width - shp.Width) / 2, z.Top + (z.Height - shp.Height) / 2
        Occupy shp, z
    End If
End Sub

' Hinh duoc ten trong tag CLG_PULSE cua o (con vat, luoi ro)
Private Function PulseShape(ByVal sld As Object, ByVal z As Object) As Object
    On Error Resume Next
    If Len(z.Tags("CLG_PULSE")) > 0 Then Set PulseShape = sld.Shapes(z.Tags("CLG_PULSE"))
End Function

' Phong to roi thu lai quanh day (nhun nhay)
Private Sub Bounce(ByVal t As Object, ByVal times As Long)
    Dim w As Double, h As Double, l As Double, tp As Double, f As Long, k As Double, i As Long
    If t Is Nothing Then Exit Sub
    w = t.Width: h = t.Height: l = t.Left: tp = t.Top
    For i = 1 To times
        For f = 1 To 8
            k = 1 + 0.1 * Sin(f / 8 * 3.14159)
            t.Width = w * k: t.Height = h * k
            t.Left = l - w * (k - 1) / 2: t.Top = tp - h * (k - 1)
            DoEvents
            Sleep 20
        Next f
    Next i
    t.Width = w: t.Height = h: t.Left = l: t.Top = tp
End Sub

' Ban 3.5: loi khen co nhan vat (tag CLG_CHEER) nhun nhay len xuong khi hien ra
Private Sub Hop(ByVal t As Object)
    Dim tp As Double, amp As Double, i As Long, f As Long
    On Error Resume Next
    If t Is Nothing Then Exit Sub
    If t.Tags("CLG_CHEER") <> "1" Then Exit Sub
    tp = t.Top
    amp = t.Height * 0.09
    If amp > 24 Then amp = 24
    For i = 1 To 3
        For f = 1 To 10
            t.Top = tp - amp * Sin(f / 10 * 3.14159)
            DoEvents
            Sleep 16
        Next f
    Next i
    t.Top = tp
End Sub

' Hien loi khen; chi nhun nhay khi vua moi hien
Private Sub ShowCheer(ByVal sld As Object, ByVal nm As String)
    Dim t As Object
    On Error Resume Next
    Set t = sld.Shapes(nm)
    If t Is Nothing Then Exit Sub
    If t.Visible = msoTrue Then Exit Sub
    t.Visible = msoTrue
    Hop t
    AutoHide sld, nm, 5
End Sub

' Ban 4.0: loi khen, thong bao chuc mung tu an sau "secs" giay (khong che ket qua).
' Dung bo hen gio cua Windows: macro ket thuc ngay, nguoi choi van bam, keo binh thuong.
Private Sub AutoHide(ByVal sld As Object, ByVal nm As String, ByVal secs As Double)
    Dim i As Long, it As Variant
    On Error Resume Next
    If mHide Is Nothing Then Set mHide = New Collection
    ' Hien lai cung mot hinh: tinh lai thoi gian tu dau
    For i = mHide.Count To 1 Step -1
        it = mHide(i)
        If it(0) Is sld And it(1) = nm Then mHide.Remove i
    Next i
    mHide.Add Array(sld, nm, Timer + secs)
    If mHideTimer = 0 Then mHideTimer = SetTimer(0, 0, 400, AddressOf CLG_HideTick)
End Sub

' Hien mot thong bao (khong phai nhom loi khen) va hen gio an
Private Sub ShowTemp(ByVal sld As Object, ByVal nm As String, ByVal secs As Double)
    On Error Resume Next
    sld.Shapes(nm).Visible = msoTrue
    AutoHide sld, nm, secs
End Sub

' Goi boi bo hen gio cua Windows (khong goi truc tiep). Het trinh chieu: an het, dung hen gio
Public Sub CLG_HideTick(ByVal hwnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
    Dim i As Long, it As Variant, nowT As Double, live As Boolean
    On Error Resume Next
    nowT = Timer
    live = (SlideShowWindows.Count > 0)
    If Not mHide Is Nothing Then
        For i = mHide.Count To 1 Step -1
            it = mHide(i)
            If (Not live) Or nowT >= it(2) Or nowT < it(2) - 3600 Then
                it(0).Shapes(CStr(it(1))).Visible = msoFalse
                mHide.Remove i
            End If
        Next i
        If mHide.Count > 0 Then Exit Sub
    End If
    KillTimer 0, mHideTimer
    mHideTimer = 0
End Sub

' Thu nho dan muc ve mot diem roi an (tra lai kich thuoc cu de Lam lai)
Private Sub ShrinkTo(ByVal shp As Object, ByVal cx As Double, ByVal cy As Double, ByVal frames As Long, ByVal dropY As Double)
    Dim w As Double, h As Double, f As Long, k As Double, y As Double
    w = shp.Width: h = shp.Height
    For f = 1 To frames
        k = 1 - 0.75 * f / frames
        y = cy + dropY * f / frames
        shp.Width = w * k: shp.Height = h * k
        shp.Left = cx - w * k / 2: shp.Top = y - h * k / 2
        DoEvents
        Sleep 18
    Next f
    shp.Visible = msoFalse
    shp.Width = w: shp.Height = h
End Sub

Private Sub FxEat(ByVal sld As Object, ByVal shp As Object, ByVal z As Object)
    On Error Resume Next
    SlideTo shp, z.Left + (z.Width - shp.Width) / 2, z.Top + (z.Height - shp.Height) / 2
    ShrinkTo shp, z.Left + z.Width / 2, z.Top + z.Height / 2, 8, 0
    Bounce PulseShape(sld, z), 2
End Sub

Private Sub FxHoop(ByVal sld As Object, ByVal shp As Object, ByVal z As Object)
    Dim net As Object, cx As Double, topY As Double, botY As Double, w As Double, h As Double
    Dim f As Long, frames As Long, k As Double, y0 As Double, y1 As Double, sc As Double, n As Long
    On Error Resume Next
    Set net = PulseShape(sld, z)
    w = shp.Width: h = shp.Height
    If net Is Nothing Then
        cx = z.Left + z.Width / 2: topY = z.Top: botY = z.Top + z.Height
    Else
        cx = net.Left + net.Width / 2: topY = net.Top: botY = net.Top + net.Height
    End If
    ' 1. Bay vong cung len ngay tren vanh ro
    y0 = topY - h * 1.1
    ArcTo shp, cx - w / 2, y0
    ' 2. Nam sau luoi (nhin nhu roi vao trong ro)
    If Not net Is Nothing Then
        Do While shp.ZOrderPosition > net.ZOrderPosition And n < 300
            shp.ZOrder msoSendBackward
            n = n + 1
        Loop
    End If
    ' 3. Roi tu do (nhanh dan) qua vanh va luoi, nho dan mot chut
    y1 = botY - h * 0.3
    frames = 18
    For f = 1 To frames
        k = (f / frames) ^ 2
        sc = 1 - 0.22 * f / frames
        shp.Width = w * sc: shp.Height = h * sc
        shp.Left = cx - w * sc / 2
        shp.Top = y0 + (y1 - y0) * k
        DoEvents
        Sleep 20
    Next f
    Shake net
    shp.Visible = msoFalse
    shp.Width = w: shp.Height = h
End Sub

' Bay theo vong cung (len cao roi ha xuong) toi vi tri moi
Private Sub ArcTo(ByVal shp As Object, ByVal x As Double, ByVal y As Double)
    Dim a As Double, b As Double, f As Long, t As Double, lift As Double
    a = shp.Left: b = shp.Top
    lift = shp.Height * 1.2
    For f = 1 To 14
        t = f / 14
        shp.Left = a + (x - a) * t
        shp.Top = b + (y - b) * t - lift * 4 * t * (1 - t)
        DoEvents
        Sleep 14
    Next f
End Sub

' Muc keo duoc: neu bam vao hinh con cua mot nhom keo duoc thi tra ve ca nhom
Private Function DragRoot(ByVal shp As Object) As Object
    Dim g As Object
    Set DragRoot = shp
    On Error Resume Next
    If shp.Tags("CLG_DRAG") = "1" Then Exit Function
    Set g = shp.ParentGroup
    If Not g Is Nothing Then
        If g.Tags("CLG_DRAG") = "1" Then Set DragRoot = g
    End If
End Function

' O chi chua mot muc (CLG_ONE, vd Xep chu): ghi o dang bi chiem va muc nam o o nao
Private Sub Occupy(ByVal shp As Object, ByVal z As Object)
    On Error Resume Next
    If z.Tags("CLG_ONE") <> "1" Then Exit Sub
    z.Tags.Add "CLG_FULL", "1"
    shp.Tags.Add "CLG_INZONE", z.Name
End Sub

Private Sub Vacate(ByVal sld As Object, ByVal shp As Object)
    On Error Resume Next
    If Len(shp.Tags("CLG_INZONE")) = 0 Then Exit Sub
    sld.Shapes(shp.Tags("CLG_INZONE")).Tags.Add "CLG_FULL", "0"
    shp.Tags.Add "CLG_INZONE", ""
End Sub

Private Function ZoneBusy(ByVal z As Object) As Boolean
    If z Is Nothing Then Exit Function
    ZoneBusy = (z.Tags("CLG_ONE") = "1" And z.Tags("CLG_FULL") = "1")
End Function

Private Sub UpdateScore(ByVal sld As Object)
    Dim s As Object, n As Long, c As Long
    On Error Resume Next
    For Each s In sld.Shapes
        If s.Tags("CLG_DRAG") = "1" And s.Tags("CLG_DECOY") <> "1" Then
            n = n + 1
            If s.Tags("CLG_DONEITEM") = "1" Then c = c + 1
        End If
    Next s
    sld.Shapes("CLG_SCORE").TextFrame.TextRange.Text = sld.Tags("CLG_TXT_SCORE") & c & "/" & n
    If c = n And n > 0 Then ShowCheer sld, "CLG_DONE"
End Sub

' ---- O noi ----------------------------------------------------------------
Private Function OverlayStart(ByVal shp As Object, ByVal sc As Double, ByVal x As Long, ByVal y As Long) As Boolean
    Dim lbl As Object, w As Long, h As Long, st As Long, ratio As Double, pad As Long, rad As Long
    Dim ri As Long, iw As Long, ih As Long, i As Long, d As Double, ins As Double
    On Error GoTo fail
    w = CLng(shp.Width * sc): h = CLng(shp.Height * sc)
    If w < 4 Or h < 4 Then Exit Function
    pad = RING + LIFT
    Set mOv = VBA.UserForms.Add("CLG_DragForm")
    ' Nen form = vien xanh dam; nen ben trong = mau cua muc; chu nam tren cung
    mOv.BackColor = RING_COLOR
    Set lbl = mOv.Controls("lblCard")
    lbl.BackStyle = 0
    lbl.WordWrap = True
    lbl.TextAlign = 2
    lbl.Caption = shp.TextFrame.TextRange.Text
    lbl.ForeColor = shp.TextFrame.TextRange.Font.Color.RGB
    lbl.Font.Name = shp.TextFrame.TextRange.Font.Name
    lbl.Font.Bold = (shp.TextFrame.TextRange.Font.Bold = msoTrue)
    mOv.Show 0
    mOvHwnd = FindWindowA("ThunderDFrame", mOv.Caption)
    If mOvHwnd = 0 Then GoTo fail
    ' Bo thanh tieu de va vien; cua so khong hien tren thanh tac vu
    st = GetWindowLongA(mOvHwnd, -16)
    SetWindowLongA mOvHwnd, -16, st And Not &HC40000
    st = GetWindowLongA(mOvHwnd, -20)
    SetWindowLongA mOvHwnd, -20, st Or &H80000 Or &H80
    SetLayeredWindowAttributes mOvHwnd, 0, 248, 2
    SetWindowPos mOvHwnd, -1, x - pad, y - pad, w + 2 * pad, h + 2 * pad, &H20 Or &H40 Or &H10
    ' Bo goc cua so theo goc cua muc (hinh chu nhat bo goc) cong them do day vien
    rad = CornerPx(shp, w, h) + pad
    SetWindowRgn mOvHwnd, CreateRoundRectRgn(0, 0, w + 2 * pad + 1, h + 2 * pad + 1, 2 * rad, 2 * rad), 1
    mOvX = x: mOvY = y
    If mShowHwnd <> 0 Then SetForegroundWindow mShowHwnd
    DoEvents
    ' Don vi form (diem) tren moi pixel
    ratio = mOv.InsideWidth / (w + 2 * pad)
    ' Nen ben trong bo goc: phan giua la mot nhan, hai dau ghep tu cac dai ngang 1 pixel
    ri = rad - RING
    iw = w + 2 * LIFT: ih = h + 2 * LIFT
    If ri > ih \ 2 Then ri = ih \ 2
    If ri > iw \ 2 Then ri = iw \ 2
    If ri < 0 Then ri = 0
    AddFill shp.Fill.ForeColor.RGB, RING, RING + ri, iw, ih - 2 * ri, ratio
    For i = 0 To ri - 1
        d = ri - i - 0.5
        ins = ri - Sqr(ri * ri - d * d)
        AddFill shp.Fill.ForeColor.RGB, RING + ins, RING + i, iw - 2 * ins, 1.6, ratio
        AddFill shp.Fill.ForeColor.RGB, RING + ins, RING + ih - i - 1.6, iw - 2 * ins, 1.6, ratio
    Next i
    lbl.Left = (RING + 2) * ratio
    lbl.Width = mOv.InsideWidth - 2 * (RING + 2) * ratio
    lbl.Font.Size = shp.TextFrame.TextRange.Font.Size * sc * ratio * (w + 2 * LIFT) / w
    lbl.AutoSize = True
    lbl.Width = mOv.InsideWidth - 2 * (RING + 2) * ratio
    lbl.Top = (mOv.InsideHeight - lbl.Height) / 2
    lbl.ZOrder 0
    OverlayStart = True
    Exit Function
fail:
    OverlayEnd
End Function

' Mot dai nen mau cua muc; toa do tinh bang pixel trong o noi
Private Sub AddFill(ByVal col As Long, ByVal px As Double, ByVal py As Double, ByVal pw As Double, ByVal ph As Double, ByVal ratio As Double)
    Dim f As Object
    If pw <= 0 Or ph <= 0 Then Exit Sub
    Set f = mOv.Controls.Add("Forms.Label.1")
    f.BackStyle = 1
    f.BackColor = col
    f.BorderStyle = 0
    f.Caption = ""
    f.Left = px * ratio
    f.Top = py * ratio
    f.Width = pw * ratio
    f.Height = ph * ratio
End Sub

' Ban kinh bo goc cua muc (pixel); 0 neu la hinh vuong goc
Private Function CornerPx(ByVal shp As Object, ByVal w As Long, ByVal h As Long) As Long
    Dim a As Double
    On Error GoTo fin
    Select Case shp.AutoShapeType
    Case 5, 151, 152: a = shp.Adjustments(1)  ' bo goc / cat goc
    Case Else: a = 0
    End Select
    If w < h Then CornerPx = CLng(a * w) Else CornerPx = CLng(a * h)
fin:
End Function

' x, y = goc tren trai cua muc (pixel); o noi lon hon muc mot khoang "pad" moi ben
Private Sub OverlayMove(ByVal x As Long, ByVal y As Long)
    If mOvHwnd = 0 Then Exit Sub
    SetWindowPos mOvHwnd, -1, x - RING - LIFT, y - RING - LIFT, 0, 0, &H1 Or &H10
    mOvX = x: mOvY = y
End Sub

Private Sub OverlayGlide(ByVal x As Long, ByVal y As Long)
    Dim a As Long, b As Long, f As Long
    a = mOvX: b = mOvY
    For f = 1 To 12
        OverlayMove a + (x - a) * f / 12, b + (y - b) * f / 12
        DoEvents
        Sleep 10
    Next f
End Sub

Private Sub OverlayShake()
    Dim a As Long, f As Long
    a = mOvX
    For f = 1 To 6
        OverlayMove a + IIf(f Mod 2 = 0, -9, 9), mOvY
        DoEvents
        Sleep 30
    Next f
    OverlayMove a, mOvY
End Sub

Private Sub OverlayEnd()
    On Error Resume Next
    If Not mOv Is Nothing Then Unload mOv
    Set mOv = Nothing
    mOvHwnd = 0
    If mShowHwnd <> 0 Then SetForegroundWindow mShowHwnd
End Sub

' ---- Keo ------------------------------------------------------------------
Public Sub CLG_KeoTha(shp As Shape)
    Dim sld As Object, pt As POINTAPI, ox As Double, oy As Double, sc As Double, dx As Double, dy As Double
    Dim lastX As Long, lastY As Long, pressed As Boolean, t As Double, z As Object, lastZ As Object
    Dim ans As String, mode As String, hadShadow As Long, useOv As Boolean, cancel As Boolean
    Dim dropL As Double, dropT As Double, homeL As Double, homeT As Double
    Dim oldLineOn As Long, oldLineColor As Long, oldLineW As Single, lineSaved As Boolean

    If mDragging Then Exit Sub
    ' Ban 3.9: muc keo la mot nhom (qua bong ro co gan): bam vao hinh con thi keo ca nhom
    Set shp = DragRoot(shp)
    ' Bo qua cu bam vua dung de tha (PowerPoint co the bao lai cu bam do)
    If mLastDrop > 0 Then
        If Abs(Timer - mLastDrop) < 0.35 Then Exit Sub
    End If
    If shp.Tags("CLG_DONEITEM") = "1" Then Exit Sub
    On Error GoTo done
    mDragging = True
    Set sld = shp.Parent
    If Len(shp.Tags("CLG_X0")) = 0 Then
        shp.Tags.Add "CLG_X0", CStr(CLng(shp.Left * 100))
        shp.Tags.Add "CLG_Y0", CStr(CLng(shp.Top * 100))
    End If
    homeL = Val(shp.Tags("CLG_X0")) / 100
    homeT = Val(shp.Tags("CLG_Y0")) / 100
    If Not SlideMap(sld, ox, oy, sc) Then GoTo done
    Vacate sld, shp
    ' Giu dung diem dang nam tren the (the khong nhay khi bat dau keo)
    GetCursorPos pt
    dx = (pt.x - ox) / sc - shp.Left
    dy = (pt.y - oy) / sc - shp.Top
    If dx < 0 Or dx > shp.Width Or dy < 0 Or dy > shp.Height Then
        dx = shp.Width / 2: dy = shp.Height / 2
    End If
    ' O noi chay theo chuot; neu khong tao duoc thi keo truc tiep hinh tren slide
    ' Muc la hinh anh: keo truc tiep tren slide (o noi chi ve duoc chu)
    ' Nhom hinh (bong ro co gan) cung keo truc tiep de giu nguyen hinh dang
    If shp.Tags("CLG_HASIMG") = "" And shp.Type <> msoGroup Then useOv = OverlayStart(shp, sc, CLng(pt.x - dx * sc), CLng(pt.y - dy * sc))
    If useOv Then
        shp.Visible = msoFalse
    ElseIf shp.Type = msoGroup Then
        ' Nhom: chi dua len tren cung, khong doi vien (vien nhom ap cho moi hinh con)
        shp.ZOrder msoBringToFront
    Else
        hadShadow = shp.Shadow.Visible
        shp.Shadow.Visible = msoFalse
        shp.ZOrder msoBringToFront
        ' Lam noi bat muc dang keo: vien xanh dam day
        oldLineOn = shp.Line.Visible
        oldLineColor = shp.Line.ForeColor.RGB
        oldLineW = shp.Line.Weight
        shp.Line.Visible = msoTrue
        shp.Line.ForeColor.RGB = RING_COLOR
        shp.Line.Weight = 6
        lineSaved = True
    End If
    ' Nut chuot con dang giu: keo roi nha de tha.
    ' Da nha (PowerPoint goi macro sau cu bam): the di theo chuot, bam lan nua de tha.
    pressed = MouseDown()
    GetCursorPos pt
    lastX = pt.x: lastY = pt.y
    t = Timer
    Do
        GetCursorPos pt
        If pt.x <> lastX Or pt.y <> lastY Then
            lastX = pt.x: lastY = pt.y
            dropL = (pt.x - ox) / sc - dx
            dropT = (pt.y - oy) / sc - dy
            If useOv Then
                OverlayMove CLng(pt.x - dx * sc), CLng(pt.y - dy * sc)
            Else
                shp.Left = dropL
                shp.Top = dropT
            End If
            Set z = ZoneAt(sld, dropL + shp.Width / 2, dropT + shp.Height / 2)
            If Not z Is lastZ Then
                GlowZone lastZ, False
                GlowZone z, True
                Set lastZ = z
            End If
        End If
        DoEvents
        Sleep 2
        If RightDown() Then cancel = True: Exit Do
        If MouseDown() Then
            pressed = True
        ElseIf pressed Then
            Exit Do
        End If
        If Abs(Timer - t) > 60 Then Exit Do
    Loop
    GlowZone lastZ, False
    dropL = (lastX - ox) / sc - dx
    dropT = (lastY - oy) / sc - dy
    Set z = ZoneAt(sld, dropL + shp.Width / 2, dropT + shp.Height / 2)
    If ZoneBusy(z) Then Set z = Nothing

    ans = shp.Tags("CLG_ANS")
    mode = sld.Tags("CLG_DROPMODE")
    ' Ban 3.3: tro tinh tong (Can thang bang, Di cho): tha vao dia / vi thi nam lai,
    ' tha ra ngoai thi ve cho cu; sau moi lan tha tinh lai tong
    If sld.Tags("CLG_SUMGAME") = "1" And Not cancel Then
        If Not z Is Nothing Then
            shp.Left = dropL: shp.Top = dropT
            If shp.Top + shp.Height > z.Top + z.Height Or z.Tags("CLG_REST") = "1" Then shp.Top = z.Top + z.Height - shp.Height
            If useOv Then OverlayEnd: shp.Visible = msoTrue
            shp.ZOrder msoBringToFront
        Else
            If useOv Then
                OverlayGlide CLng(ox + homeL * sc), CLng(oy + homeT * sc)
                shp.Left = homeL: shp.Top = homeT
                shp.Visible = msoTrue
                OverlayEnd
            Else
                BackHome shp
            End If
        End If
        SumUpdate sld, True
        GoTo done
    End If
    ' Muc tha vao o phai nam tren o (khong bi o che mat)
    If Not cancel And Not z Is Nothing Then shp.ZOrder msoBringToFront
    If Not cancel And Not z Is Nothing And mode = "STAY" Then
        ' Giu nguyen cho tha, cham khi bam Kiem tra (o chi chua mot muc: dat gon vao giua o)
        If z.Tags("CLG_ONE") = "1" Then
            shp.Left = z.Left + (z.Width - shp.Width) / 2: shp.Top = z.Top + (z.Height - shp.Height) / 2
            Occupy shp, z
        Else
            shp.Left = dropL: shp.Top = dropT
        End If
        If useOv Then OverlayEnd: shp.Visible = msoTrue
    ElseIf Not cancel And Not z Is Nothing And z.Tags("CLG_ZONE") = ans Then
        shp.Left = dropL: shp.Top = dropT
        If useOv Then OverlayEnd: shp.Visible = msoTrue
        MarkCorrect sld, shp, z
        UpdateScore sld
    Else
        ' Tha sai (lac nhe) hoac ra ngoai / huy: ve cho cu
        If useOv Then
            If Not cancel And Not z Is Nothing Then OverlayShake: Shake PulseShape(sld, z)
            OverlayGlide CLng(ox + (homeL) * sc), CLng(oy + (homeT) * sc)
            shp.Left = homeL: shp.Top = homeT
            shp.Visible = msoTrue
            OverlayEnd
        Else
            If Not cancel And Not z Is Nothing Then Shake shp: Shake PulseShape(sld, z)
            BackHome shp
        End If
    End If
done:
    On Error Resume Next
    If useOv Then
        OverlayEnd
        If shp.Tags("CLG_DONEITEM") <> "1" Or Len(shp.Tags("CLG_OKSHAPE")) = 0 Then shp.Visible = msoTrue
    End If
    If hadShadow <> 0 Then shp.Shadow.Visible = msoTrue
    If lineSaved Then
        shp.Line.ForeColor.RGB = oldLineColor
        shp.Line.Weight = oldLineW
        shp.Line.Visible = oldLineOn
    End If
    mDragging = False
    mLastDrop = Timer
End Sub

Public Sub CLG_KiemTra(shp As Shape)
    Dim sld As Object, s As Object, z As Object
    On Error Resume Next
    Set sld = shp.Parent
    For Each s In sld.Shapes
        If s.Tags("CLG_DRAG") = "1" And s.Tags("CLG_DONEITEM") <> "1" Then
            Set z = ZoneAt(sld, s.Left + s.Width / 2, s.Top + s.Height / 2)
            If Not z Is Nothing Then
                If z.Tags("CLG_ZONE") = s.Tags("CLG_ANS") Then
                    MarkCorrect sld, s, z
                Else
                    Shake s
                    Vacate sld, s
                    BackHome s
                End If
            End If
        End If
    Next s
    UpdateScore sld
End Sub

Public Sub CLG_DapAnKeo(shp As Shape)
    Dim sld As Object, s As Object, z As Object, zz As Object
    On Error Resume Next
    Set sld = shp.Parent
    ' O chi chua mot muc: giai phong cac o dang bi muc chua dung chiem
    For Each s In sld.Shapes
        If s.Tags("CLG_ONE") = "1" Then s.Tags.Add "CLG_FULL", "0"
    Next s
    For Each s In sld.Shapes
        If s.Tags("CLG_DRAG") = "1" Then
            If s.Tags("CLG_DONEITEM") = "1" And Len(s.Tags("CLG_INZONE")) > 0 Then
                sld.Shapes(s.Tags("CLG_INZONE")).Tags.Add "CLG_FULL", "1"
            Else
                s.Tags.Add "CLG_INZONE", ""
            End If
        End If
    Next s
    For Each s In sld.Shapes
        If s.Tags("CLG_DRAG") = "1" And s.Tags("CLG_DONEITEM") <> "1" And s.Tags("CLG_DECOY") <> "1" Then
            Set z = Nothing
            For Each zz In sld.Shapes
                If z Is Nothing And zz.Tags("CLG_ZONE") = s.Tags("CLG_ANS") And Len(zz.Tags("CLG_ZONE")) > 0 And Not ZoneBusy(zz) Then Set z = zz
            Next zz
            MarkCorrect sld, s, z
        End If
    Next s
    UpdateScore sld
End Sub

Public Sub CLG_LamLai(shp As Shape)
    Dim sld As Object, s As Object, nm As Variant
    On Error Resume Next
    Set sld = shp.Parent
    For Each s In sld.Shapes
        If s.Tags("CLG_ONE") = "1" Then s.Tags.Add "CLG_FULL", "0"
        If s.Tags("CLG_DRAG") = "1" Then
            s.Visible = msoTrue
            s.Tags.Add "CLG_DONEITEM", "0"
            s.Tags.Add "CLG_INZONE", ""
            If Len(s.Tags("CLG_X0")) > 0 Then
                s.Left = Val(s.Tags("CLG_X0")) / 100
                s.Top = Val(s.Tags("CLG_Y0")) / 100
            End If
            If Len(s.Tags("CLG_OKSHAPE")) > 0 Then
                For Each nm In Split(s.Tags("CLG_OKSHAPE"), "|")
                    sld.Shapes(CStr(nm)).Visible = msoFalse
                Next nm
            End If
        End If
    Next s
    sld.Shapes("CLG_DONE").Visible = msoFalse
    UpdateScore sld
End Sub

Public Sub CLG_AnThongBao(shp As Shape)
    On Error Resume Next
    shp.Visible = msoFalse
End Sub

' ===========================================================================
'  Giai doan 3: Keo co, Co on tap, Phong thoat hiem, Tim tu, Cong cu lop hoc
'  Chu tieng Viet do add-in ghi san vao Tags cua slide (CLG_TXT_...).
' ===========================================================================
Private Function SepC() As String
    SepC = ChrW(&H241F)
End Function

Private Function TagItem(ByVal sld As Object, ByVal tagName As String, ByVal i As Long) As String
    Dim parts As Variant
    parts = Split(sld.Tags(tagName), SepC())
    If i >= 0 And i <= UBound(parts) Then TagItem = parts(i)
End Function

Private Sub SetText(ByVal sld As Object, ByVal nm As String, ByVal txt As String)
    On Error Resume Next
    sld.Shapes(nm).TextFrame.TextRange.Text = txt
End Sub

Private Sub ShowShape(ByVal sld As Object, ByVal nm As String, ByVal onOff As Boolean)
    On Error Resume Next
    sld.Shapes(nm).Visible = IIf(onOff, msoTrue, msoFalse)
End Sub

' Hien / an moi hinh co tag CLG_GROUP = g
Private Sub ShowGroup(ByVal sld As Object, ByVal g As String, ByVal onOff As Boolean)
    Dim s As Object
    For Each s In sld.Shapes
        If s.Tags("CLG_GROUP") = g Then s.Visible = IIf(onOff, msoTrue, msoFalse)
    Next s
End Sub

Private Sub Pause(ByVal ms As Long)
    Dim t As Single
    t = Timer
    Do While (Timer - t) * 1000 < ms And Timer >= t
        DoEvents
        Sleep 10
    Loop
End Sub

' ---- Keo co ---------------------------------------------------------------
Public Sub CLG_KeoCoTrai(shp As Shape)
    KeoCoMove shp.Parent, -1
End Sub

Public Sub CLG_KeoCoPhai(shp As Shape)
    KeoCoMove shp.Parent, 1
End Sub

Private Sub KeoCoMove(ByVal sld As Object, ByVal dirn As Long)
    Dim pos As Long, steps As Long, stepW As Double, s As Object, f As Long, dx As Double
    On Error GoTo done
    If sld.Tags("CLG_WON") = "1" Then Exit Sub
    pos = CLng(Val(sld.Tags("CLG_POS")))
    steps = CLng(Val(sld.Tags("CLG_STEPS")))
    stepW = Val(sld.Tags("CLG_STEPW"))
    pos = pos + dirn
    sld.Tags.Add "CLG_POS", CStr(pos)
    dx = dirn * stepW / 10
    For f = 1 To 10
        For Each s In sld.Shapes
            If s.Tags("CLG_ROPE") = "1" Then s.Left = s.Left + dx
        Next s
        DoEvents
        Sleep 18
    Next f
    If Abs(pos) >= steps Then
        SetText sld, "CLG_WIN", IIf(pos < 0, sld.Tags("CLG_NAME_L"), sld.Tags("CLG_NAME_R")) & sld.Tags("CLG_TXT_WIN")
        sld.Tags.Add "CLG_WON", "1"
        ShowTemp sld, "CLG_WIN", 5
        KeoCoKidsEnd sld, pos
    End If
done:
End Sub

' Nhan vat keo co: pos = 0 ve tu the keo; pos < 0 doi trai thang; pos > 0 doi phai thang
Private Sub KeoCoKidsEnd(ByVal sld As Object, ByVal pos As Long)
    Dim has As Boolean, s As Object
    For Each s In sld.Shapes
        If s.Tags("CLG_KID") = "CLG_KL_PULL" Then has = True: Exit For
    Next s
    If Not has Then Exit Sub
    ' Khi co doi thang: an day, cac ban dung tai cho nhay mung / buon
    ShowShape sld, "CLG_Rope", (pos = 0)
    ShowShape sld, "CLG_Knot", (pos = 0)
    ShowKid sld, "CLG_KL_PULL", (pos = 0)
    ShowKid sld, "CLG_KR_PULL", (pos = 0)
    ShowKid sld, "CLG_KL_WIN", (pos < 0)
    ShowKid sld, "CLG_KL_SAD", (pos > 0)
    ShowKid sld, "CLG_KR_WIN", (pos > 0)
    ShowKid sld, "CLG_KR_SAD", (pos < 0)
End Sub

' ---- Nhan vat: moi bo phan cung tag CLG_KID; moc la khung an (hoac nhom) ----
Private Sub ShowKid(ByVal sld As Object, ByVal owner As String, ByVal onOff As Boolean)
    Dim s As Object
    For Each s In sld.Shapes
        If s.Tags("CLG_KID") = owner Then s.Visible = IIf(onOff, msoTrue, msoFalse)
    Next s
End Sub

' Cac hinh cung nhan vat voi moc (chi moc neu la quan co thuong)
Private Function KidParts(ByVal sld As Object, ByVal anchor As Object) As Collection
    Dim c As New Collection, s As Object, own As String
    own = anchor.Tags("CLG_KID")
    If Len(own) = 0 Then
        c.Add anchor
    Else
        For Each s In sld.Shapes
            If s.Tags("CLG_KID") = own Then c.Add s
        Next s
    End If
    Set KidParts = c
End Function

' Dua moc toi (x, y); cac bo phan di theo
Private Sub KidMoveTo(ByVal parts As Collection, ByVal anchor As Object, ByVal x As Double, ByVal y As Double)
    Dim s As Object, dx As Double, dy As Double
    dx = x - anchor.Left: dy = y - anchor.Top
    For Each s In parts
        s.Left = s.Left + dx
        s.Top = s.Top + dy
    Next s
End Sub

Public Sub CLG_KeoCoCau(shp As Shape)
    Dim sld As Object, n As Long, qi As Long
    On Error GoTo done
    Set sld = shp.Parent
    n = CLng(Val(sld.Tags("CLG_N")))
    qi = (CLng(Val(sld.Tags("CLG_QI"))) + 1) Mod n
    sld.Tags.Add "CLG_QI", CStr(qi)
    SetText sld, "CLG_Q", sld.Tags("CLG_TXT_Q") & (qi + 1) & ": " & TagItem(sld, "CLG_QS", qi)
    SetText sld, "CLG_A", TagItem(sld, "CLG_AS", qi)
    ShowShape sld, "CLG_A", False
done:
End Sub

Public Sub CLG_KeoCoDapAn(shp As Shape)
    ShowShape shp.Parent, "CLG_A", True
End Sub

Public Sub CLG_KeoCoLai(shp As Shape)
    Dim sld As Object, pos As Long, stepW As Double, s As Object
    On Error GoTo done
    Set sld = shp.Parent
    pos = CLng(Val(sld.Tags("CLG_POS")))
    stepW = Val(sld.Tags("CLG_STEPW"))
    For Each s In sld.Shapes
        If s.Tags("CLG_ROPE") = "1" Then s.Left = s.Left - pos * stepW
    Next s
    sld.Tags.Add "CLG_POS", "0"
    sld.Tags.Add "CLG_QI", "-1"
    sld.Tags.Add "CLG_WON", ""
    ShowShape sld, "CLG_WIN", False
    KeoCoKidsEnd sld, 0
    CLG_KeoCoCau shp
done:
End Sub

' ---- Co on tap ------------------------------------------------------------
Private Sub CoTokenTo(ByVal sld As Object, ByVal team As Long, ByVal sq As Long, ByVal animate As Boolean)
    Dim tok As Object, x As Double, y As Double, a As Double, b As Double, f As Long, ox As Double, oy As Double, parts As Collection
    Set tok = sld.Shapes("CLG_Tok" & team)
    ox = Val(sld.Tags("CLG_TOKOFF")) * IIf((team - 1) Mod 2 = 0, -1, 1)
    oy = Val(sld.Tags("CLG_TOKOFF")) * IIf(team <= 2, -1, 1)
    x = Val(sld.Tags("CLG_SQX_" & sq)) + ox - tok.Width / 2
    y = Val(sld.Tags("CLG_SQY_" & sq)) + oy - tok.Height / 2
    Set parts = KidParts(sld, tok)
    If animate Then
        a = tok.Left: b = tok.Top
        For f = 1 To 8
            KidMoveTo parts, tok, a + (x - a) * f / 8, b + (y - b) * f / 8
            DoEvents
            Sleep 15
        Next f
    End If
    KidMoveTo parts, tok, x, y
End Sub

Public Sub CLG_CoTung(shp As Shape)
    Dim sld As Object, team As Long, teams As Long, n As Long, p As Long, v As Long, f As Long, k As Long
    On Error GoTo done
    Set sld = shp.Parent
    If sld.Tags("CLG_BUSY") = "1" Then Exit Sub
    If sld.Shapes("CLG_PopBox").Visible = msoTrue Then Exit Sub
    sld.Tags.Add "CLG_BUSY", "1"
    teams = CLng(Val(sld.Tags("CLG_TEAMS")))
    n = CLng(Val(sld.Tags("CLG_N")))
    team = CLng(Val(sld.Tags("CLG_TURN")))
    If team < 1 Then team = 1
    Randomize
    For f = 1 To 12
        SetText sld, "CLG_Dice", CStr(Int(Rnd() * 6) + 1)
        Pause 40 + f * 8
    Next f
    v = Int(Rnd() * 6) + 1
    SetText sld, "CLG_Dice", CStr(v)
    p = CLng(Val(sld.Tags("CLG_P_" & team)))
    For k = 1 To v
        If p >= n + 1 Then Exit For
        p = p + 1
        CoTokenTo sld, team, p, True
        Pause 60
    Next k
    sld.Tags.Add "CLG_P_" & team, CStr(p)
    If p >= n + 1 Then
        SetText sld, "CLG_PopQ", TagItem(sld, "CLG_NAMES", team - 1) & sld.Tags("CLG_TXT_WIN")
        SetText sld, "CLG_PopA", ""
    Else
        SetText sld, "CLG_PopQ", TagItem(sld, "CLG_NAMES", team - 1) & " - " & sld.Tags("CLG_TXT_SQ") & " " & p & ":" & vbCr & TagItem(sld, "CLG_QS", p - 1)
        SetText sld, "CLG_PopA", TagItem(sld, "CLG_AS", p - 1)
    End If
    ShowGroup sld, "POP", True
    ShowShape sld, "CLG_PopA", False
    team = team Mod teams + 1
    sld.Tags.Add "CLG_TURN", CStr(team)
    SetText sld, "CLG_Turn", sld.Tags("CLG_TXT_TURN") & TagItem(sld, "CLG_NAMES", team - 1)
done:
    On Error Resume Next
    sld.Tags.Add "CLG_BUSY", "0"
End Sub

Public Sub CLG_CoDapAn(shp As Shape)
    ShowShape shp.Parent, "CLG_PopA", True
End Sub

Public Sub CLG_CoDong(shp As Shape)
    ShowGroup shp.Parent, "POP", False
End Sub

Public Sub CLG_CoLai(shp As Shape)
    Dim sld As Object, t As Long, teams As Long
    On Error GoTo done
    Set sld = shp.Parent
    teams = CLng(Val(sld.Tags("CLG_TEAMS")))
    For t = 1 To teams
        sld.Tags.Add "CLG_P_" & t, "0"
        CoTokenTo sld, t, 0, False
    Next t
    sld.Tags.Add "CLG_TURN", "1"
    sld.Tags.Add "CLG_BUSY", "0"
    SetText sld, "CLG_Turn", sld.Tags("CLG_TXT_TURN") & TagItem(sld, "CLG_NAMES", 0)
    SetText sld, "CLG_Dice", "?"
    ShowGroup sld, "POP", False
done:
End Sub

' ---- Phong thoat hiem -----------------------------------------------------
Private Sub RoomShow(ByVal sld As Object)
    Dim code As String, typed As String, i As Long, s As String
    code = sld.Tags("CLG_CODE")
    typed = sld.Tags("CLG_TYPED")
    For i = 1 To Len(code)
        If i <= Len(typed) Then s = s & Mid$(typed, i, 1) Else s = s & "_"
        If i < Len(code) Then s = s & " "
    Next i
    SetText sld, "CLG_CodeBox", s
End Sub

Public Sub CLG_PhimSo(shp As Shape)
    Dim sld As Object, typed As String
    On Error GoTo done
    Set sld = shp.Parent
    If sld.Shapes("CLG_DoorOpen").Visible = msoTrue Then Exit Sub
    typed = sld.Tags("CLG_TYPED")
    If Len(typed) < Len(sld.Tags("CLG_CODE")) Then typed = typed & shp.Tags("CLG_KEY")
    sld.Tags.Add "CLG_TYPED", typed
    SetText sld, "CLG_Msg", ""
    RoomShow sld
done:
End Sub

Public Sub CLG_PhimXoa(shp As Shape)
    Dim sld As Object
    Set sld = shp.Parent
    sld.Tags.Add "CLG_TYPED", ""
    RoomShow sld
End Sub

Public Sub CLG_PhimMo(shp As Shape)
    Dim sld As Object, box As Object, a As Double, f As Long
    On Error GoTo done
    Set sld = shp.Parent
    If sld.Tags("CLG_TYPED") = sld.Tags("CLG_CODE") Then
        ShowShape sld, "CLG_DoorClosed", False
        ShowShape sld, "CLG_DoorOpen", True
        ShowShape sld, "CLG_NextRoom", True
        SetText sld, "CLG_Msg", sld.Tags("CLG_TXT_OK")
    Else
        SetText sld, "CLG_Msg", sld.Tags("CLG_TXT_NO")
        Set box = sld.Shapes("CLG_CodeBox")
        a = box.Left
        For f = 1 To 6
            box.Left = a + IIf(f Mod 2 = 0, -8, 8)
            DoEvents
            Sleep 35
        Next f
        box.Left = a
        sld.Tags.Add "CLG_TYPED", ""
        RoomShow sld
    End If
done:
End Sub

Public Sub CLG_GoiY(shp As Shape)
    ShowShape shp.Parent, "CLG_HintBox", True
End Sub

' Bat dau: dat lai moi phong cua tro nay roi sang slide ke tiep
Public Sub CLG_ThoatHiemBatDau(shp As Shape)
    Dim sld As Object, s As Object, id As String
    On Error Resume Next
    id = shp.Parent.Tags("CLG_ID")
    For Each sld In ActivePresentation.Slides
        If sld.Tags("CLG_ID") = id And Len(sld.Tags("CLG_CODE")) > 0 Then
            sld.Tags.Add "CLG_TYPED", ""
            RoomShow sld
            ShowShape sld, "CLG_DoorClosed", True
            ShowShape sld, "CLG_DoorOpen", False
            ShowShape sld, "CLG_NextRoom", False
            ShowShape sld, "CLG_HintBox", False
            SetText sld, "CLG_Msg", ""
        End If
    Next sld
    SlideShowWindows(1).View.Next
End Sub

' ---- Tim tu trong bang chu --------------------------------------------------
Private Function TTCell(ByVal sld As Object, ByVal r As Long, ByVal c As Long) As Object
    Set TTCell = sld.Shapes("CLG_C_" & r & "_" & c)
End Function

Private Function TTColor(ByVal k As Long) As Long
    TTColor = Choose((k Mod 8) + 1, RGB(255, 202, 40), RGB(129, 199, 132), RGB(100, 181, 246), RGB(240, 98, 146), _
                     RGB(255, 167, 38), RGB(186, 104, 200), RGB(77, 208, 225), RGB(174, 213, 129))
End Function

Private Sub TTPaint(ByVal sld As Object, ByVal k As Long)
    Dim p As Variant, i As Long
    p = Split(TagItem(sld, "CLG_WP", k), ",")
    For i = 0 To CLng(p(4)) - 1
        With TTCell(sld, CLng(p(0)) + i * CLng(p(2)), CLng(p(1)) + i * CLng(p(3)))
            .Fill.ForeColor.RGB = TTColor(k)
        End With
    Next i
    sld.Shapes("CLG_W_" & k).TextFrame2.TextRange.Font.Strike = msoSingleStrike
    sld.Tags.Add "CLG_F_" & k, "1"
End Sub

Public Sub CLG_TimTuChon(shp As Shape)
    Dim sld As Object, parts As Variant, r As Long, c As Long, st As String, r0 As Long, c0 As Long
    Dim k As Long, n As Long, p As Variant, r1 As Long, c1 As Long, hit As Long, nf As Long
    On Error GoTo done
    Set sld = shp.Parent
    parts = Split(shp.Name, "_")
    r = CLng(parts(2)): c = CLng(parts(3))
    st = sld.Tags("CLG_START")
    If Len(st) = 0 Then
        sld.Tags.Add "CLG_START", r & "," & c
        sld.Tags.Add "CLG_STARTCOL", CStr(shp.Fill.ForeColor.RGB)
        shp.Fill.ForeColor.RGB = CLng(sld.Tags("CLG_COL_SEL"))
        Exit Sub
    End If
    p = Split(st, ",")
    r0 = CLng(p(0)): c0 = CLng(p(1))
    sld.Tags.Add "CLG_START", ""
    TTCell(sld, r0, c0).Fill.ForeColor.RGB = CLng(sld.Tags("CLG_STARTCOL"))
    n = CLng(Val(sld.Tags("CLG_N")))
    hit = -1
    For k = 0 To n - 1
        p = Split(TagItem(sld, "CLG_WP", k), ",")
        r1 = CLng(p(0)) + (CLng(p(4)) - 1) * CLng(p(2))
        c1 = CLng(p(1)) + (CLng(p(4)) - 1) * CLng(p(3))
        If (r0 = CLng(p(0)) And c0 = CLng(p(1)) And r = r1 And c = c1) Or (r = CLng(p(0)) And c = CLng(p(1)) And r0 = r1 And c0 = c1) Then hit = k
    Next k
    If hit >= 0 Then
        TTPaint sld, hit
        For k = 0 To n - 1
            If sld.Tags("CLG_F_" & k) = "1" Then nf = nf + 1
        Next k
        If nf = n Then ShowTemp sld, "CLG_WIN", 5
    Else
        shp.Fill.ForeColor.RGB = CLng(sld.Tags("CLG_COL_BAD"))
        DoEvents
        Pause 350
        shp.Fill.ForeColor.RGB = CLng(sld.Tags("CLG_COL_N"))
        ' O da to mau (thuoc tu da tim) giu nguyen mau cu
        For k = 0 To n - 1
            If sld.Tags("CLG_F_" & k) = "1" Then TTPaint sld, k
        Next k
    End If
done:
End Sub

Public Sub CLG_TimTuDapAn(shp As Shape)
    Dim sld As Object, k As Long
    Set sld = shp.Parent
    For k = 0 To CLng(Val(sld.Tags("CLG_N"))) - 1
        TTPaint sld, k
    Next k
End Sub

Public Sub CLG_TimTuLai(shp As Shape)
    Dim sld As Object, s As Object, k As Long
    Set sld = shp.Parent
    For Each s In sld.Shapes
        If Left$(s.Name, 6) = "CLG_C_" Then s.Fill.ForeColor.RGB = CLng(sld.Tags("CLG_COL_N"))
    Next s
    For k = 0 To CLng(Val(sld.Tags("CLG_N"))) - 1
        sld.Tags.Add "CLG_F_" & k, ""
        sld.Shapes("CLG_W_" & k).TextFrame2.TextRange.Font.Strike = msoNoStrike
    Next k
    sld.Tags.Add "CLG_START", ""
    ShowShape sld, "CLG_WIN", False
End Sub

' ---- Cong cu lop hoc: dong ho dem nguoc, chia nhom ---------------------------
Private Sub ClockShow(ByVal sld As Object, ByVal secs As Long)
    If secs < 0 Then secs = 0
    SetText sld, "CLG_Time", Format$(secs \ 60, "00") & ":" & Format$(secs Mod 60, "00")
End Sub

Public Sub CLG_DongHoDat(shp As Shape)
    Dim sld As Object
    Set sld = shp.Parent
    mClockRun = False
    sld.Tags.Add "CLG_LEFT", shp.Tags("CLG_SEC")
    sld.Tags.Add "CLG_TOTAL", shp.Tags("CLG_SEC")
    ShowShape sld, "CLG_TimeUp", False
    ClockShow sld, CLng(Val(shp.Tags("CLG_SEC")))
End Sub

Public Sub CLG_DongHoChay(shp As Shape)
    Dim sld As Object, endT As Double, leftS As Long, nowLeft As Long, lastShown As Long
    On Error GoTo done
    Set sld = shp.Parent
    If mClockRun Then Exit Sub
    leftS = CLng(Val(sld.Tags("CLG_LEFT")))
    If leftS <= 0 Then leftS = CLng(Val(sld.Tags("CLG_TOTAL")))
    ShowShape sld, "CLG_TimeUp", False
    mClockRun = True
    endT = Timer + leftS
    lastShown = -1
    Do While mClockRun
        nowLeft = CLng(endT - Timer + 0.49)
        If endT - Timer > 43200 Then nowLeft = CLng(endT - Timer - 86400 + 0.49)
        If nowLeft <> lastShown Then
            ClockShow sld, nowLeft
            sld.Tags.Add "CLG_LEFT", CStr(nowLeft)
            lastShown = nowLeft
        End If
        If nowLeft <= 0 Then
            mClockRun = False
            ShowShape sld, "CLG_TimeUp", True
            Exit Do
        End If
        DoEvents
        Sleep 50
    Loop
done:
    mClockRun = False
End Sub

Public Sub CLG_DongHoDung(shp As Shape)
    mClockRun = False
End Sub

Public Sub CLG_DongHoLai(shp As Shape)
    Dim sld As Object
    Set sld = shp.Parent
    mClockRun = False
    sld.Tags.Add "CLG_LEFT", sld.Tags("CLG_TOTAL")
    ShowShape sld, "CLG_TimeUp", False
    ClockShow sld, CLng(Val(sld.Tags("CLG_TOTAL")))
End Sub

Public Sub CLG_ChiaNhom(shp As Shape)
    Dim sld As Object, names As Variant, n As Long, g As Long, i As Long, j As Long, t As String, k As Long
    Dim txt() As String
    On Error GoTo done
    Set sld = shp.Parent
    names = Split(sld.Tags("CLG_NAMES"), SepC())
    n = UBound(names) + 1
    g = CLng(Val(sld.Tags("CLG_GROUPS")))
    Randomize
    For i = n - 1 To 1 Step -1
        j = Int(Rnd() * (i + 1))
        t = names(i): names(i) = names(j): names(j) = t
    Next i
    ReDim txt(1 To g)
    For i = 0 To n - 1
        k = (i Mod g) + 1
        If Len(txt(k)) > 0 Then txt(k) = txt(k) & vbCr
        txt(k) = txt(k) & names(i)
    Next i
    For k = 1 To g
        SetText sld, "CLG_Grp" & k, txt(k)
    Next k
done:
End Sub

' ---- Lat cap tim hinh (ban 3.0) -------------------------------------------
Private Function LCName(ByVal sld As Object, ByVal t As Long) As String
    LCName = TagItem(sld, "CLG_NAMES", t - 1)
End Function

Private Sub LCScores(ByVal sld As Object)
    Dim t As Long, teams As Long, cur As Long
    On Error Resume Next
    teams = CLng(Val(sld.Tags("CLG_TEAMS")))
    cur = CLng(Val(sld.Tags("CLG_TURN")))
    For t = 1 To teams
        SetText sld, "CLG_TScore" & t, LCName(sld, t) & ": " & sld.Tags("CLG_S_" & t)
        With sld.Shapes("CLG_TScore" & t).Line
            If t = cur Then
                .Visible = msoTrue: .ForeColor.RGB = RGB(255, 213, 79): .Weight = 4
            Else
                .Visible = msoFalse
            End If
        End With
    Next t
    SetText sld, "CLG_Turn", sld.Tags("CLG_TXT_TURN") & LCName(sld, cur)
End Sub

Private Sub LCNextTurn(ByVal sld As Object)
    Dim teams As Long, cur As Long
    teams = CLng(Val(sld.Tags("CLG_TEAMS")))
    If teams < 1 Then teams = 1
    cur = CLng(Val(sld.Tags("CLG_TURN"))) Mod teams + 1
    sld.Tags.Add "CLG_TURN", CStr(cur)
    LCScores sld
End Sub

Private Sub LCAddScore(ByVal sld As Object, ByVal t As Long, ByVal pts As Long)
    sld.Tags.Add "CLG_S_" & t, CStr(CLng(Val(sld.Tags("CLG_S_" & t))) + pts)
    LCScores sld
End Sub

' Hai o thu nho dan roi bien mat (lo anh phia duoi)
Private Sub LCVanish(ByVal a As Object, ByVal b As Object)
    Dim f As Long, aw As Double, ah As Double, ax As Double, ay As Double
    Dim bw As Double, bh As Double, bx As Double, by As Double, k As Double
    aw = a.Width: ah = a.Height: ax = a.Left: ay = a.Top
    bw = b.Width: bh = b.Height: bx = b.Left: by = b.Top
    For f = 1 To 8
        k = 1 - f / 9
        a.Width = aw * k: a.Height = ah * k: a.Left = ax + aw * (1 - k) / 2: a.Top = ay + ah * (1 - k) / 2
        b.Width = bw * k: b.Height = bh * k: b.Left = bx + bw * (1 - k) / 2: b.Top = by + bh * (1 - k) / 2
        DoEvents
        Sleep 25
    Next f
    a.Visible = msoFalse: b.Visible = msoFalse
    a.Width = aw: a.Height = ah: a.Left = ax: a.Top = ay
    b.Width = bw: b.Height = bh: b.Left = bx: b.Top = by
End Sub

Private Sub LCFinish(ByVal sld As Object)
    Dim t As Long, teams As Long, best As Long, bestT As Long, tie As Boolean, v As Long, txt As String
    teams = CLng(Val(sld.Tags("CLG_TEAMS")))
    best = -1
    For t = 1 To teams
        v = CLng(Val(sld.Tags("CLG_S_" & t)))
        If v > best Then
            best = v: bestT = t: tie = False
        ElseIf v = best Then
            tie = True
        End If
    Next t
    If teams <= 1 Then
        txt = sld.Tags("CLG_TXT_DONE")
    ElseIf tie Then
        txt = sld.Tags("CLG_TXT_TIE")
    Else
        txt = sld.Tags("CLG_TXT_END") & LCName(sld, bestT)
    End If
    SetText sld, "CLG_Msg", txt
    ShowShape sld, "CLG_Msg", True
End Sub

Public Sub CLG_LatCap(shp As Shape)
    Dim sld As Object, idx As Long, first As Long, fa As Object, fb As Object
    On Error GoTo done
    Set sld = shp.Parent
    If sld.Tags("CLG_BUSY") = "1" Then Exit Sub
    If sld.Tags("CLG_KEYSHOWN") = "1" Then Exit Sub
    idx = CLng(Val(shp.Tags("CLG_IDX")))
    If idx < 1 Then Exit Sub
    first = CLng(Val(sld.Tags("CLG_OPEN1")))
    If first = idx Then Exit Sub
    sld.Tags.Add "CLG_BUSY", "1"
    ShowShape sld, "CLG_Back" & idx, False
    ShowShape sld, "CLG_Face" & idx, True
    If first = 0 Then
        sld.Tags.Add "CLG_OPEN1", CStr(idx)
        GoTo done
    End If
    sld.Tags.Add "CLG_OPEN1", "0"
    Set fa = sld.Shapes("CLG_Face" & first)
    Set fb = sld.Shapes("CLG_Face" & idx)
    If fa.Tags("CLG_PAIR") = fb.Tags("CLG_PAIR") Then
        Pause 700
        LCVanish fa, fb
        LCAddScore sld, CLng(Val(sld.Tags("CLG_TURN"))), CLng(Val(sld.Tags("CLG_PTS")))
        sld.Tags.Add "CLG_LEFT", CStr(CLng(Val(sld.Tags("CLG_LEFT"))) - 1)
        If CLng(Val(sld.Tags("CLG_LEFT"))) <= 0 Then LCFinish sld
    Else
        Pause 300
        Shake fa
        Shake fb
        Pause 1300
        fa.Visible = msoFalse: fb.Visible = msoFalse
        ShowShape sld, "CLG_Back" & first, True
        ShowShape sld, "CLG_Back" & idx, True
        LCNextTurn sld
    End If
done:
    On Error Resume Next
    sld.Tags.Add "CLG_BUSY", "0"
End Sub

' Bam o diem cua mot doi: cong diem thuong (doan dung tu khoa)
Public Sub CLG_LatCapThuong(shp As Shape)
    Dim sld As Object, t As Long
    On Error Resume Next
    Set sld = shp.Parent
    t = CLng(Val(shp.Tags("CLG_TEAM")))
    If t < 1 Then Exit Sub
    LCAddScore sld, t, CLng(Val(sld.Tags("CLG_BONUS")))
    Shake shp
End Sub

' Bam o luot: chuyen luot cho doi sau
Public Sub CLG_LatCapLuot(shp As Shape)
    On Error Resume Next
    If shp.Parent.Tags("CLG_BUSY") = "1" Then Exit Sub
    LCNextTurn shp.Parent
End Sub

' Bam TU KHOA: mo het anh va hien tu khoa
Public Sub CLG_LatCapKhoa(shp As Shape)
    Dim sld As Object, i As Long, n As Long, k As String
    On Error Resume Next
    Set sld = shp.Parent
    If sld.Tags("CLG_BUSY") = "1" Then Exit Sub
    n = CLng(Val(sld.Tags("CLG_N")))
    For i = 1 To n
        ShowShape sld, "CLG_Back" & i, False
        ShowShape sld, "CLG_Face" & i, False
    Next i
    sld.Tags.Add "CLG_KEYSHOWN", "1"
    sld.Tags.Add "CLG_OPEN1", "0"
    k = sld.Tags("CLG_KEYTXT")
    If Len(k) > 0 Then
        SetText sld, "CLG_Msg", sld.Tags("CLG_TXT_KEY") & k
        ShowShape sld, "CLG_Msg", True
    End If
End Sub

Public Sub CLG_LatCapLai(shp As Shape)
    LCReset shp.Parent
End Sub

' Nut BAT DAU o slide gioi thieu: dat lai bang roi sang slide choi
Public Sub CLG_LatCapBatDau(shp As Shape)
    Dim sld As Object, id As String
    On Error Resume Next
    id = shp.Parent.Tags("CLG_ID")
    For Each sld In ActivePresentation.Slides
        If sld.Tags("CLG_ID") = id And Len(sld.Tags("CLG_LEFT")) > 0 Then LCReset sld
    Next sld
    SlideShowWindows(1).View.Next
End Sub

Private Sub LCReset(ByVal sld As Object)
    Dim i As Long, n As Long, t As Long, teams As Long
    On Error Resume Next
    n = CLng(Val(sld.Tags("CLG_N")))
    teams = CLng(Val(sld.Tags("CLG_TEAMS")))
    For i = 1 To n
        ShowShape sld, "CLG_Face" & i, False
        ShowShape sld, "CLG_Back" & i, True
    Next i
    For t = 1 To teams
        sld.Tags.Add "CLG_S_" & t, "0"
    Next t
    sld.Tags.Add "CLG_LEFT", CStr(n \ 2)
    sld.Tags.Add "CLG_OPEN1", "0"
    sld.Tags.Add "CLG_TURN", "1"
    sld.Tags.Add "CLG_KEYSHOWN", "0"
    sld.Tags.Add "CLG_BUSY", "0"
    ShowShape sld, "CLG_Msg", False
    LCScores sld
End Sub

' ---- Tro tinh tong: Can thang bang, Di cho (ban 3.3) ------------------------
Private Function SumZone(ByVal sld As Object) As Object
    On Error Resume Next
    Set SumZone = sld.Shapes("CLG_SumZone")
End Function

Private Function InRect(ByVal shp As Object, ByVal z As Object) As Boolean
    Dim cx As Double, cy As Double
    cx = shp.Left + shp.Width / 2: cy = shp.Top + shp.Height / 2
    InRect = (cx >= z.Left And cx <= z.Left + z.Width And cy >= z.Top And cy <= z.Top + z.Height)
End Function

Private Function SumIn(ByVal sld As Object, ByVal z As Object, ByVal inside As Collection) As Double
    Dim s As Object, t As Double
    For Each s In sld.Shapes
        If s.Tags("CLG_DRAG") = "1" And s.Visible = msoTrue Then
            If InRect(s, z) Then
                t = t + Val(s.Tags("CLG_VAL"))
                inside.Add s
            End If
        End If
    Next s
    SumIn = t
End Function

Private Function FmtNum(ByVal v As Double, ByVal money As Boolean) As String
    If money Then
        FmtNum = Replace(Format$(v, "#,##0"), ",", ".")
    ElseIf v = Int(v) Then
        FmtNum = CStr(CLng(v))
    Else
        FmtNum = CStr(v)
    End If
End Function

' Tinh tong trong dia / vi, nghieng can, ghi thong bao, khen khi dung
Private Sub SumUpdate(ByVal sld As Object, ByVal animate As Boolean)
    Dim z As Object, inside As New Collection, sum As Double, target As Double, money As Boolean
    Dim beam As Object, ang As Double, curA As Double, halfL As Double, dy As Double, curDy As Double, prevDy As Double
    Dim f As Long, frames As Long, d As Double, a As Double, s As Object, it As Variant, msg As String
    On Error Resume Next
    Set z = SumZone(sld)
    If z Is Nothing Then Exit Sub
    target = Val(sld.Tags("CLG_TARGET"))
    money = (sld.Tags("CLG_MONEY") = "1")
    sum = SumIn(sld, z, inside)
    SetText sld, "CLG_SumLbl", sld.Tags("CLG_TXT_SUM") & FmtNum(sum, money) & sld.Tags("CLG_UNIT")
    If Abs(sum - target) < 0.0001 Then
        msg = ""
        ShowCheer sld, "CLG_Praise"
    ElseIf sum < target Then
        msg = sld.Tags("CLG_TXT_LESS")
        ShowShape sld, "CLG_Praise", False
    Else
        msg = sld.Tags("CLG_TXT_MORE")
        ShowShape sld, "CLG_Praise", False
    End If
    SetText sld, "CLG_SumMsg", msg
    ' Can: nghieng don va dua hai dia len xuong
    Set beam = Nothing
    Set beam = sld.Shapes("CLG_Beam")
    If beam Is Nothing Then Exit Sub
    If target <= 0 Then target = 1
    ang = 14 * (sum - target) / target
    If ang > 14 Then ang = 14
    If ang < -14 Then ang = -14
    halfL = beam.Width / 2
    dy = halfL * Sin(ang * 3.14159265 / 180)
    curDy = Val(sld.Tags("CLG_DY"))
    curA = beam.Rotation
    If curA > 180 Then curA = curA - 360
    frames = IIf(animate, 10, 1)
    prevDy = curDy
    For f = 1 To frames
        d = curDy + (dy - curDy) * f / frames
        a = curA + (ang - curA) * f / frames
        beam.Rotation = IIf(a < 0, a + 360, a)
        For Each s In sld.Shapes
            If s.Tags("CLG_SIDE") = "L" Then s.Top = Val(s.Tags("CLG_BT")) - d
            If s.Tags("CLG_SIDE") = "R" Then s.Top = Val(s.Tags("CLG_BT")) + d
        Next s
        For Each it In inside
            it.Top = it.Top + (d - prevDy)
        Next it
        prevDy = d
        If animate Then DoEvents: Sleep 20
    Next f
    sld.Tags.Add "CLG_DY", Trim$(Str$(dy))
End Sub

' DAP AN: dua dung bo qua can / to tien (ghi san trong CLG_SOL) vao dia / vi
Public Sub CLG_TongDapAn(shp As Shape)
    Dim sld As Object, z As Object, s As Object, sol As String, n As Long, k As Long, x As Double, y As Double
    On Error Resume Next
    Set sld = shp.Parent
    Set z = SumZone(sld)
    If z Is Nothing Then Exit Sub
    TongVe sld
    sol = "," & sld.Tags("CLG_SOL") & ","
    For Each s In sld.Shapes
        If s.Tags("CLG_DRAG") = "1" Then
            If InStr(sol, "," & s.Tags("CLG_IDX") & ",") > 0 Then n = n + 1
        End If
    Next s
    For Each s In sld.Shapes
        If s.Tags("CLG_DRAG") = "1" Then
            If InStr(sol, "," & s.Tags("CLG_IDX") & ",") > 0 Then
                x = z.Left + (z.Width / (n + 1)) * (k + 1) - s.Width / 2
                y = z.Top + z.Height - s.Height - (k Mod 2) * s.Height * 0.4
                SlideTo s, x, y
                k = k + 1
            End If
        End If
    Next s
    SumUpdate sld, True
End Sub

' Dua moi muc ve cho cu (khong tinh lai)
Private Sub TongVe(ByVal sld As Object)
    Dim s As Object
    For Each s In sld.Shapes
        If s.Tags("CLG_DRAG") = "1" And Len(s.Tags("CLG_X0")) > 0 Then
            s.Left = Val(s.Tags("CLG_X0")) / 100
            s.Top = Val(s.Tags("CLG_Y0")) / 100
            s.Visible = msoTrue
        End If
    Next s
End Sub

Public Sub CLG_TongLai(shp As Shape)
    Dim sld As Object
    On Error Resume Next
    Set sld = shp.Parent
    TongVe sld
    SumUpdate sld, True
End Sub
