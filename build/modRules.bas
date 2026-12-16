Attribute VB_Name = "modRules"
Option Explicit
' ---------------------------------------------------------------------------
'  Tuy bien dot 4 (ban 2.2): luat choi chung cho moi tro
'   SHUF = 1     tron thu tu cau hoi moi lan tao
'   SHUFOPT = 1  tron thu tu phuong an A B C D (Trac nghiem, Do hinh, Leo thang)
'   TIMER = n    dong ho n giay tu chay o moi slide co so cau (Cau 3/10...)
' ---------------------------------------------------------------------------

' Tro ma thu tu dong mang y nghia (khong tron)
Public Function OrderFixed(ByVal g As String) As Boolean
    Select Case g
        Case "SAPXEP", "OCHU", "LEOTHANG", "BANGDIEM", "DUAVEDICH", "CONGCU", "BANGO", "GANNHAN", "DIEMKHAC", "KHOBAU", "VONGQUAY", "BOCTHAM"
            OrderFixed = True
    End Select
End Function

Public Function HasAbcd(ByVal g As String) As Boolean
    HasAbcd = (g = "LOAITRU" Or g = "DOHINH" Or g = "LEOTHANG" Or g = "NEMBONG")
End Function

' Tro co dong ho rieng hoac khong co slide cau hoi
Public Function TimerOK(ByVal g As String) As Boolean
    Select Case g
        Case "NHANH", "VONGQUAY", "BOCTHAM", "BANGDIEM", "DUAVEDICH", "CONGCU", "TIMTU", "LATCAP", "GHEPTRANH", "TRUCTG"
            TimerOK = False
        Case Else
            TimerOK = True
    End Select
End Function

Public Function ApplyRowRules(ByVal g As String, ByVal rows As Collection, ByVal cfg As String) As Collection
    Dim out As Collection, n As Long, i As Long, ord() As Long, arr() As Variant, r As Variant
    Set out = rows
    If CfgGet(cfg, "SHUFOPT") = "1" And HasAbcd(g) Then
        Set out = New Collection
        For Each r In rows
            out.Add ShuffleAbcd(r)
        Next r
    End If
    If CfgGet(cfg, "SHUF") = "1" And Not OrderFixed(g) And out.Count > 1 Then
        n = out.Count
        ReDim arr(1 To n)
        For i = 1 To n
            arr(i) = out(i)
        Next i
        ReDim ord(0 To n - 1)
        For i = 0 To n - 1
            ord(i) = i + 1
        Next i
        ShuffleLongs ord
        Set out = New Collection
        For i = 0 To n - 1
            out.Add arr(ord(i))
        Next i
    End If
    Set ApplyRowRules = out
End Function

' Dong trac nghiem: cot 1..4 la A..D, cot 5 la dap an (chu cai). Tron cac cot co noi dung.
Private Function ShuffleAbcd(ByVal r As Variant) As Variant
    Dim a() As String, i As Long, cols() As Long, n As Long, ord() As Long, key As Long, newKey As Long, vals() As String
    If UBound(r) < 5 Then ShuffleAbcd = r: Exit Function
    ReDim a(0 To UBound(r))
    For i = 0 To UBound(r)
        a(i) = CStr(r(i))
    Next i
    key = InStr(1, "ABCD", UCase$(Left$(Trim$(a(5)), 1)))
    If key = 0 Then ShuffleAbcd = r: Exit Function
    ReDim cols(0 To 3)
    For i = 1 To 4
        If Len(Trim$(a(i))) > 0 Then cols(n) = i: n = n + 1
    Next i
    If n < 2 Then ShuffleAbcd = r: Exit Function
    ReDim ord(0 To n - 1)
    ReDim vals(0 To n - 1)
    For i = 0 To n - 1
        ord(i) = cols(i)
        vals(i) = a(cols(i))
    Next i
    ShuffleLongs ord
    For i = 0 To n - 1
        a(cols(i)) = vals(ColPos(cols, ord(i), n))
        If ord(i) = key Then newKey = cols(i)
    Next i
    If newKey > 0 Then a(5) = Mid$("ABCD", newKey, 1)
    ShuffleAbcd = a
End Function

Private Function ColPos(ByRef cols() As Long, ByVal v As Long, ByVal n As Long) As Long
    Dim i As Long
    For i = 0 To n - 1
        If cols(i) = v Then ColPos = i: Exit Function
    Next i
End Function

' Dong ho cho moi slide cau hoi: thanh mong o mep duoi rut dan, het gio hien nhan HET GIO
Public Sub AddTimers(ByVal id As String, ByVal g As String, ByVal cfg As String, ByRef th As ThemeT)
    Dim s As Slide, sec As Long, bar As Shape, pill As Shape, eff As Effect
    sec = CLng(Val(CfgGet(cfg, "TIMER")))
    If sec < 3 Or Not TimerOK(g) Then Exit Sub
    If sec > 600 Then sec = 600
    For Each s In ActivePresentation.Slides
        If s.Tags(TAG_KIND) = "GAME" And s.Tags(TAG_ID) = id And s.Tags("CLG_Q") = "1" And s.SlideShowTransition.Hidden = msoFalse Then
            Set bar = s.Shapes.AddShape(msoShapeRectangle, 0, SH * 0.982, SW, SH * 0.018)
            bar.Fill.Solid: bar.Fill.ForeColor.RGB = th.Accent
            bar.Line.Visible = msoFalse
            bar.Name = "CLG_QTimer"
            Set pill = AddBox(s, SW * 0.4, SH * 0.885, SW * 0.2, SH * 0.08, th.Bad, TX(U("H\u1ebeT GI\u1edc!"), U("TIME'S UP!")), FS(20), th.OnPrimary, th, True, msoShapeRoundedRectangle)
            pill.Adjustments(1) = 0.5
            pill.Name = "CLG_QTimeUp"
            On Error Resume Next
            Set eff = s.TimeLine.MainSequence.AddEffect(bar, msoAnimEffectWipe, , msoAnimTriggerWithPrevious, 1)
            eff.Exit = msoTrue
            eff.Timing.Duration = sec
            eff.EffectParameters.Direction = msoAnimDirectionRight
            Set eff = s.TimeLine.MainSequence.AddEffect(pill, msoAnimEffectAppear, , msoAnimTriggerWithPrevious, 2)
            eff.Timing.TriggerDelayTime = sec
            On Error GoTo 0
        End If
    Next s
End Sub
