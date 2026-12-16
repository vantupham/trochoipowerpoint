Attribute VB_Name = "modPolish"
' ===========================================================================
'  Hoan thien giao dien sau khi tao tro (ban 1.3, dot A)
'   - Nut chinh (Tiep, Ket thuc, Bat dau) va nut phu (Dap an, Dat lai, Choi lai,
'     Ve bang...) thong nhat kieu vien thuoc trong moi tro
'   - Bo vien trang day con sot tren cac hop mau
'   - Chu danh cho giao vien (luu .pptm, bat macro) chuyen vao phan Ghi chu cua slide
' ===========================================================================
Option Explicit

Private Function Squash(ByVal s As String) As String
    Squash = LCase$(Replace(Replace(Replace(s, " ", ""), ChrW(160), ""), vbCr, ""))
End Function

Private Function InList(ByVal txt As String, ByVal lst As Variant) As Boolean
    Dim v As Variant, q As String
    q = Squash(txt)
    If Len(q) = 0 Then Exit Function
    For Each v In lst
        If q = Squash(CStr(v)) Then InList = True: Exit Function
    Next v
End Function

' Kieu nut: primary = nen mau chinh; nguoc lai = nen trang, vien mau chinh
Public Sub StyleButton(ByVal shp As Shape, ByVal primary As Boolean, ByRef th As ThemeT)
    Dim col As Long
    On Error Resume Next
    If shp.AutoShapeType <> msoShapeRoundedRectangle Then shp.AutoShapeType = msoShapeRoundedRectangle
    shp.Adjustments(1) = 0.5
    shp.Fill.Visible = msoTrue
    shp.Fill.Solid
    If primary Then
        shp.Fill.ForeColor.RGB = th.Primary
        shp.Line.Visible = msoFalse
        col = BestText(th.Primary, th.Primary, th.OnPrimary)
        SoftShadow shp
    Else
        shp.Fill.ForeColor.RGB = th.Card
        shp.Line.Visible = msoTrue
        shp.Line.ForeColor.RGB = th.Primary
        shp.Line.Weight = 2
        col = BestText(th.Card, th.Card, th.Primary)
        shp.Shadow.Visible = msoFalse
    End If
    shp.TextFrame.TextRange.Font.Color.RGB = col
    shp.TextFrame.TextRange.Font.Bold = msoTrue
End Sub

Private Sub AddTeacherNote(ByVal s As Slide, ByVal txt As String)
    Dim body As Shape, cur As String
    On Error Resume Next
    Set body = s.NotesPage.Shapes.Placeholders(2)
    If body Is Nothing Then Exit Sub
    cur = body.TextFrame.TextRange.Text
    If InStr(1, cur, txt) > 0 Then Exit Sub
    If Len(cur) > 0 Then cur = cur & vbCr
    body.TextFrame.TextRange.Text = cur & txt
End Sub

' ---------------------------------------------------------------------------
'  Ban 1.5 (dot B): phuong an co mau va hinh ky hieu co dinh, ket qua dung co
'  dau tich, phuong an sai mo di kem dau xoa (thay cho hop xam gach ngang)
' ---------------------------------------------------------------------------
Private Sub PrefixMark(ByVal shp As Shape, ByVal mark As String, ByVal col As Long)
    Dim tr As TextRange
    Set tr = shp.TextFrame.TextRange
    If Len(tr.Text) = 0 Then Exit Sub
    If Left$(tr.Text, 1) = mark Then Exit Sub
    tr.InsertBefore mark & "  "
    tr.Characters(1, 1).Font.Color.RGB = col
End Sub

Private Sub MarkOption(ByVal shp As Shape, ByVal k As Long)
    If k < 1 Or k > 4 Then Exit Sub
    PrefixMark shp, OptSymbol(k), OptColor(k)
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = OptColor(k)
    shp.Line.Weight = 2.25
End Sub

Private Sub MarkWrong(ByVal shp As Shape, ByRef th As ThemeT)
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = Mix(th.Card, RGB(190, 190, 190), 0.45)
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = Mix(th.Card, RGB(150, 150, 150), 0.6)
    shp.Line.Weight = 1
    shp.Shadow.Visible = msoFalse
    shp.TextFrame2.TextRange.Font.Strike = msoNoStrike
    shp.TextFrame.TextRange.Font.Color.RGB = RGB(128, 128, 128)
    If Len(shp.TextFrame.TextRange.Text) > 1 Then PrefixMark shp, ChrW(10006), th.Bad
End Sub

Private Sub PolishChoice(ByVal shp As Shape, ByRef th As ThemeT)
    Dim nm As String
    nm = shp.Name
    If nm Like "CLG_Opt#" Then
        MarkOption shp, CLng(Right$(nm, 1))
    ElseIf nm Like "CLG_Word#" Then
        MarkOption shp, CLng(Right$(nm, 1))
    ElseIf nm Like "CLG_Result#" Or nm Like "CLG_WordResult#" Or nm Like "CLG_KeyDone*" Then
        If shp.TextFrame2.TextRange.Font.Strike = msoSingleStrike Then
            MarkWrong shp, th
        ElseIf Len(shp.TextFrame.TextRange.Text) > 1 And shp.Fill.ForeColor.RGB = th.Good Then
            PrefixMark shp, ChrW(10004), shp.TextFrame.TextRange.Font.Color.RGB
        End If
    ElseIf nm = "CLG_FeedbackOk" Then
        PrefixMark shp, ChrW(10004), shp.TextFrame.TextRange.Font.Color.RGB
    ElseIf nm = "CLG_FeedbackNo" Then
        PrefixMark shp, ChrW(10006), shp.TextFrame.TextRange.Font.Color.RGB
    End If
End Sub

' Ban 1.6: ghi chu cho giao vien o slide dau cua tro (lay tu GoiY.txt)
Public Sub AddGuideNotes(ByVal id As String, ByVal g As String)
    Dim s As Slide, first As Slide, ents As Collection, t As String, x As String
    On Error Resume Next
    For Each s In ActivePresentation.Slides
        If s.Tags(TAG_ID) = id And s.Tags(TAG_KIND) = "GAME" Then
            Set first = s
            Exit For
        End If
    Next s
    If first Is Nothing Then Exit Sub
    Set ents = GoiYEntries(g)
    If ents Is Nothing Then Exit Sub
    If ents.Count = 0 Then Exit Sub
    t = U("G\u1ee2I \u00dd CHO GI\u00c1O VI\u00caN (h\u1ecdc sinh kh\u00f4ng th\u1ea5y ph\u1ea7n n\u00e0y)")
    x = GoiYJoin(ents, "MUC", "")
    If Len(x) > 0 Then t = t & vbCr & U("D\u00f9ng \u0111\u1ec3: ") & x
    x = GoiYJoin(ents, "LOP", U("\u2022 "))
    If Len(x) > 0 Then t = t & vbCr & U("Khi l\u00ean l\u1edbp:") & vbCr & x
    x = GoiYJoin(ents, "MEO", U("\u2022 "))
    If Len(x) > 0 Then t = t & vbCr & U("M\u1eb9o n\u1ed9i dung:") & vbCr & x
    t = t & vbCr & U("Th\u00eam \u00fd t\u01b0\u1edfng: T\u00f9y ch\u1ec9nh > \u00dd t\u01b0\u1edfng.")
    AddTeacherNote first, t
End Sub

Public Sub PolishSlides(ByVal id As String, ByRef th As ThemeT)
    Dim s As Slide, shp As Shape, prim As Variant, secd As Variant, txt As String, i As Long
    Dim dels As Collection, v As Variant
    prim = Array(TX(U("Ti\u1ebfp  \u25ba"), U("Next \u25ba")), TX(U("K\u1ebft th\u00fac  \u25ba"), U("Finish \u25ba")), TX(U("B\u1eaeT \u0110\u1ea6U  \u25ba"), U("START \u25ba")), _
                 TX(U("Ph\u00f2ng ti\u1ebfp  \u25ba"), U("Next room \u25ba")), TX(U("Tho\u00e1t ra  \u25ba"), U("Escape \u25ba")))
    secd = Array(TX(U("\u0110\u00c1P \u00c1N"), U("ANSWER")), TX(U("\u0110\u1eb7t l\u1ea1i"), U("Reset")), TX(U("Ch\u01a1i l\u1ea1i"), U("Play again")), _
                 TX(U("L\u00e0m l\u1ea1i"), U("Reset")), TX(U("C\u00e2u ti\u1ebfp"), U("Next question")))
    On Error Resume Next
    For Each s In ActivePresentation.Slides
        If s.Tags(TAG_ID) = id Then
            Set dels = New Collection
            For i = 1 To s.Shapes.Count
                Set shp = s.Shapes(i)
                txt = ""
                If shp.Type <> msoGroup And Len(shp.Tags("CLG_KID")) = 0 Then
                    If shp.HasTextFrame Then txt = shp.TextFrame.TextRange.Text
                    If shp.Type = msoTextBox And InStr(1, txt, ".pptm") > 0 Then
                        ' Chu cho giao vien: dua vao Ghi chu
                        AddTeacherNote s, txt
                        dels.Add shp.Name
                    ElseIf shp.Type = msoAutoShape Then
                        PolishChoice shp, th
                        If shp.Name = "CLG_Next" Or InList(txt, prim) Then
                            StyleButton shp, True, th
                            FixArrow s, shp
                        ElseIf shp.Name = "CLG_Back" Or InList(txt, secd) Or (Left$(LTrim$(txt), 1) = ChrW(9668) And shp.ActionSettings(ppMouseClick).Action <> ppActionRunMacro) Then
                            StyleButton shp, False, th
                            FixArrow s, shp
                        ElseIf shp.Line.Visible = msoTrue And shp.Line.ForeColor.RGB = RGB(255, 255, 255) And shp.Line.Weight >= 4 Then
                            ' Vien trang day (hop tieu de, bang thang...)
                            shp.Line.Visible = msoFalse
                        End If
                    End If
                End If
            Next i
            For Each v In dels
                s.Shapes(CStr(v)).Delete
            Next v
        End If
    Next s
End Sub

' ---------------------------------------------------------------------------
'  Ban 2.5: mui ten tren nut (? cuoi chu, ? dau chu) ve bang tam giac deu
'  thay cho ky tu cua phong (ky tu ? cua Segoe UI dai va hep).
'  Nut an, nut chay macro hoac co hieu ung: dung ky tu ? / ? phong Segoe UI Symbol.
' ---------------------------------------------------------------------------
Private Sub FixArrow(ByVal s As Slide, ByVal b As Shape)
    Dim t As String, core As String, tr As TextRange, isRight As Boolean, isLeft As Boolean
    Dim sz As Single, col As Long, triB As Single, triH As Single, gap As Single, tw As Single, total As Single
    Dim ml As Single, cx As Single, cy As Single, tri As Shape
    On Error GoTo fallback
    If Not b.HasTextFrame Then Exit Sub
    Set tr = b.TextFrame.TextRange
    t = tr.Text
    isRight = (Right$(RTrim$(t), 1) = ChrW(9658))
    isLeft = (Left$(LTrim$(t), 1) = ChrW(9668))
    If Not isRight And Not isLeft Then Exit Sub
    If b.Visible = msoFalse Then GoTo fallback
    If b.ActionSettings(ppMouseClick).Action = ppActionRunMacro Then GoTo fallback
    If IsAnimated(s, b) Then GoTo fallback
    core = Trim$(t)
    If isRight Then core = RTrim$(Left$(core, Len(core) - 1))
    If isLeft Then core = LTrim$(Mid$(core, 2))
    If Len(core) = 0 Then GoTo fallback
    sz = tr.Font.Size
    col = tr.Font.Color.RGB
    tr.Text = core
    ' Tam giac deu: canh dung = triB, chieu ngang = triB * 0.866
    triB = sz * 0.62
    triH = triB * 0.866
    gap = sz * 0.38
    tw = tr.BoundWidth
    total = tw + gap + triH
    If tw <= 0 Or total > b.Width * 0.94 Then
        tr.Text = t
        GoTo fallback
    End If
    ml = (b.Width - total) / 2
    tr.ParagraphFormat.Alignment = ppAlignLeft
    b.TextFrame.WordWrap = msoFalse
    b.TextFrame.MarginRight = 0
    If isRight Then
        b.TextFrame.MarginLeft = ml
        cx = b.Left + ml + tw + gap + triH / 2
    Else
        b.TextFrame.MarginLeft = ml + triH + gap
        cx = b.Left + ml + triH / 2
    End If
    cy = b.Top + b.Height / 2
    ' Khung truoc khi xoay: rong triB, cao triH; xoay 90 do -> nhon sang phai
    Set tri = s.Shapes.AddShape(msoShapeIsoscelesTriangle, cx - triB / 2, cy - triH / 2, triB, triH)
    tri.Rotation = IIf(isRight, 90, 270)
    tri.Fill.Solid
    tri.Fill.ForeColor.RGB = col
    tri.Line.Visible = msoFalse
    tri.Shadow.Visible = msoFalse
    tri.Name = b.Name & "_Arrow"
    tri.Tags.Add "CLG_ARROW", "1"
    ' Bam vao mui ten cung nhu bam vao nut
    With b.ActionSettings(ppMouseClick)
        tri.ActionSettings(ppMouseClick).Action = .Action
        If .Action = ppActionHyperlink Then
            tri.ActionSettings(ppMouseClick).Hyperlink.Address = .Hyperlink.Address
            tri.ActionSettings(ppMouseClick).Hyperlink.SubAddress = .Hyperlink.SubAddress
        End If
    End With
    tri.ZOrder msoBringToFront
    Exit Sub
fallback:
    On Error Resume Next
    GlyphArrow b
End Sub

' Doi ky tu ? / ? thanh ? / ? phong Segoe UI Symbol (can doi hon)
Private Sub GlyphArrow(ByVal b As Shape)
    Dim tr As TextRange, i As Long, ch As String
    On Error Resume Next
    Set tr = b.TextFrame.TextRange
    For i = 1 To tr.Characters.Count
        ch = tr.Characters(i, 1).Text
        If ch = ChrW(9658) Or ch = ChrW(9668) Then
            tr.Characters(i, 1).Text = IIf(ch = ChrW(9658), ChrW(9654), ChrW(9664))
            tr.Characters(i, 1).Font.Name = "Segoe UI Symbol"
            tr.Characters(i, 1).Font.Size = tr.Font.Size * 0.8
        End If
    Next i
End Sub

Private Function IsAnimated(ByVal s As Slide, ByVal b As Shape) As Boolean
    Dim e As Effect, sq As Sequence
    On Error Resume Next
    For Each e In s.TimeLine.MainSequence
        If e.Shape.Name = b.Name Then IsAnimated = True: Exit Function
    Next e
    For Each sq In s.TimeLine.InteractiveSequences
        For Each e In sq
            If e.Shape.Name = b.Name Then IsAnimated = True: Exit Function
            If e.Timing.TriggerShape.Name = b.Name Then IsAnimated = True: Exit Function
        Next e
    Next sq
End Function
