Attribute VB_Name = "modPrint"
Option Explicit
' ---------------------------------------------------------------------------
'  Phieu hoc tap in duoc (ban 1.8)
'   Tao mot tep moi kho A4 doc tu noi dung tro dang chon:
'   cac trang phieu cho hoc sinh, roi cac trang dap an cho giao vien.
'   Hinh o cot cau hoi duoc chep sang phieu (anh nho ben trai).
' ---------------------------------------------------------------------------

Private Const PW As Single = 595.3
Private Const PH As Single = 841.9
Private Const ML As Single = 48
Private Const MT As Single = 36
Private Const MB As Single = 54
Private Const PFONT As String = "Arial"
Private Const IMG_H As Single = 64

Private mP As Presentation
Private mS As Slide
Private mY As Single
Private mHead As String
Private mPage As Long

Private Function CW() As Single
    CW = PW - 2 * ML
End Function

Public Sub CLG_OnPrint(control As Object)
    On Error GoTo fail
    MakePrintSheet
    Exit Sub
fail:
    Say U("Không tạo được phiếu in: ") & Err.Description, 16
End Sub

' Loai phieu cua tung tro ("" = khong co phieu)
Public Function PrintKind(ByVal g As String) As String
    Select Case g
        Case "KEOCO", "TRONGCAY", "HAIQUA", "HOPQUA", "MANHGHEP", "NHANH", "COONTAP", "BANGO", "KHOBAU", "THOATHIEM", "THEGHINHO"
            PrintKind = "QA"
        Case "DUNGSAI": PrintKind = "TF"
        Case "LOAITRU", "LEOTHANG", "DOHINH", "NEMBONG": PrintKind = "MC"
        Case "HAITHAT": PrintKind = "HAITHAT"
        Case "MECUNG", "NHANBIET", "DIENTU", "CHOTHUAN": PrintKind = "CHOICE"
        Case "OCHU": PrintKind = "OCHU"
        Case "XEPCHU": PrintKind = "XEPCHU"
        Case "DOANCHU": PrintKind = "DOANCHU"
        Case "NOICAP", "LATTHE", "LATCAP": PrintKind = "PAIR"
        Case "PHANLOAI": PrintKind = "GROUP"
        Case "SAPXEP": PrintKind = "ORDER"
    End Select
End Function

Private Sub MakePrintSheet()
    Dim inS As Slide, g As String, kind As String, rows As Collection, opts As Variant, title As String
    Set inS = NeedInputSlide(U("In phiếu học tập"))
    If inS Is Nothing Then Exit Sub
    g = inS.Tags(TAG_GAME)
    kind = PrintKind(g)
    If Len(kind) = 0 Then
        Say U("Trò ") & GameTitle(g) & U(" chơi trên màn hình nên chưa có phiếu in. Phiếu in có ở các trò hỏi đáp, đúng sai, trắc nghiệm, ô chữ, xếp chữ, nối cặp, phân loại, sắp xếp."), 48
        Exit Sub
    End If
    Set gImgSlide = inS
    Set rows = ReadRows(FindTable(inS, "DATA").Table)
    If rows.Count = 0 Then
        Say U("Bảng nhập liệu đang trống."), 48
        Exit Sub
    End If
    opts = ReadOpts(FindTable(inS, "OPTS").Table)
    title = Trim$(CStr(opts(0)))
    If Len(title) = 0 Then title = GameTitle(g)
    mHead = title

    Set mP = Application.Presentations.Add(msoTrue)
    mP.PageSetup.SlideWidth = PW
    mP.PageSetup.SlideHeight = PH
    mPage = 0

    ' --- Phieu hoc sinh
    NewPage
    Para U("PHIẾU HỌC TẬP"), 13, True, 0, RGB(90, 90, 90), 2
    Para title, 20, True, 0, RGB(20, 20, 20), 2
    Para U("Họ và tên: ") & String$(48, ".") & U("   Lớp: ") & String$(14, "."), 12, False, 0, RGB(40, 40, 40), 1, 14
    Select Case kind
        Case "QA": SheetQA g, rows, False
        Case "TF": SheetTF rows, False
        Case "MC": SheetMC g, rows, False
        Case "HAITHAT": SheetHaiThat rows, False
        Case "CHOICE": SheetChoice g, rows, False
        Case "OCHU": SheetOChu rows, False
        Case "XEPCHU", "DOANCHU": SheetWord kind, rows, False
        Case "PAIR": SheetPair rows, False
        Case "GROUP": SheetGroup rows, False
        Case "ORDER": SheetOrder rows, False
    End Select

    ' --- Dap an giao vien (trang moi)
    NewPage
    Para U("ĐÁP ÁN (dành cho giáo viên)"), 16, True, 0, RGB(183, 28, 28), 2
    Para title, 13, True, 0, RGB(60, 60, 60), 2, 12
    Select Case kind
        Case "QA": SheetQA g, rows, True
        Case "TF": SheetTF rows, True
        Case "MC": SheetMC g, rows, True
        Case "HAITHAT": SheetHaiThat rows, True
        Case "CHOICE": SheetChoice g, rows, True
        Case "OCHU": SheetOChu rows, True
        Case "XEPCHU", "DOANCHU": SheetWord kind, rows, True
        Case "PAIR": SheetPair rows, True
        Case "GROUP": SheetGroup rows, True
        Case "ORDER": SheetOrder rows, True
    End Select

    Set gImgSlide = Nothing
    On Error Resume Next
    mP.Windows(1).Activate
    mP.Windows(1).View.GotoSlide 1
    On Error GoTo 0
    Say U("Đã tạo phiếu in (") & mPage & U(" trang A4) trong một tệp mới. Vào Tệp > In để in, hoặc Tệp > Lưu thành PDF. Muốn sửa chữ, sửa thẳng trên trang. Bài giảng gốc không bị thay đổi."), 64
End Sub

' ---------------------------------------------------------------------------
'  Trang va doan van
' ---------------------------------------------------------------------------
Private Sub NewPage()
    Dim t As Shape, ln As Shape
    mPage = mPage + 1
    Set mS = mP.Slides.Add(mP.Slides.Count + 1, 12)
    Set t = MakeText(mS, ML, MT - 18, CW(), mHead, 9, False, RGB(130, 130, 130), 1)
    Set t = MakeText(mS, ML, PH - MB + 18, CW(), U("Trang ") & mPage, 9, False, RGB(130, 130, 130), 3)
    Set ln = mS.Shapes.AddLine(ML, MT, PW - ML, MT)
    ln.Line.ForeColor.RGB = RGB(200, 200, 200)
    ln.Line.Weight = 0.75
    mY = MT + 12
End Sub

Private Function MakeText(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal text As String, _
                          ByVal size As Single, ByVal bold As Boolean, ByVal color As Long, ByVal align As Long) As Shape
    Dim t As Shape
    Set t = s.Shapes.AddTextbox(1, x, y, w, 16)
    With t.TextFrame
        .WordWrap = msoTrue
        .AutoSize = 1
        .MarginLeft = 0: .MarginRight = 0: .MarginTop = 1: .MarginBottom = 1
        .TextRange.Text = text
        .TextRange.ParagraphFormat.Alignment = align
        With .TextRange.Font
            .Name = PFONT
            .Size = size
            .Bold = IIf(bold, msoTrue, msoFalse)
            .Color.RGB = color
        End With
    End With
    Set MakeText = t
End Function

' Them mot doan; sang trang moi neu khong du cho
Private Sub Para(ByVal text As String, ByVal size As Single, ByVal bold As Boolean, ByVal indent As Single, _
                 ByVal color As Long, Optional ByVal align As Long = 1, Optional ByVal gap As Single = 6)
    Dim t As Shape
    Set t = MakeText(mS, ML + indent, mY, CW() - indent, text, size, bold, color, align)
    If mY + t.Height > PH - MB And mY > MT + 20 Then
        t.Delete
        NewPage
        Set t = MakeText(mS, ML + indent, mY, CW() - indent, text, size, bold, color, align)
    End If
    mY = mY + t.Height + gap
End Sub

' Hai cot tren cung mot hang (ti le: phan cua cot trai)
Private Sub Row2(ByVal a As String, ByVal b As String, ByVal ratio As Single, ByVal indent As Single, _
                 Optional ByVal size As Single = 12, Optional ByVal gap As Single = 4)
    Dim t1 As Shape, t2 As Shape, w As Single, h As Single, k As Long
    w = CW() - indent
    For k = 1 To 2
        Set t1 = MakeText(mS, ML + indent, mY, w * ratio - 8, a, size, False, RGB(20, 20, 20), 1)
        Set t2 = MakeText(mS, ML + indent + w * ratio, mY, w * (1 - ratio), b, size, False, RGB(20, 20, 20), 1)
        h = t1.Height
        If t2.Height > h Then h = t2.Height
        If mY + h <= PH - MB Or mY <= MT + 20 Or k = 2 Then Exit For
        t1.Delete
        t2.Delete
        NewPage
    Next k
    mY = mY + h + gap
End Sub

' Cau hoi danh so; neu o co hinh thi chep hinh nho ben trai
Private Sub Question(ByVal n As Long, ByVal cell As String, Optional ByVal prefix As String = "")
    Dim id As Long, cap As String, pic As Shape, src As Shape, t1 As Shape, t2 As Shape, k As Long, h As Single, qText As String
    If ImgParse(cell, id, cap) Then
        Set src = ImgFind(id)
        qText = n & ". " & prefix & cap
        If Not src Is Nothing Then
            For k = 1 To 2
                Set pic = Nothing
                Set t2 = Nothing
                On Error Resume Next
                src.Copy
                Set pic = mS.Shapes.Paste(1)
                On Error GoTo 0
                If pic Is Nothing Then Exit For
                pic.LockAspectRatio = msoTrue
                pic.Height = IMG_H
                If pic.Width > IMG_H * 1.8 Then pic.Width = IMG_H * 1.8
                pic.Left = ML + 18
                pic.Top = mY
                Set t1 = MakeText(mS, ML, mY, 18, n & ".", 13, True, RGB(20, 20, 20), 1)
                h = pic.Height
                If Len(cap) > 0 Or Len(prefix) > 0 Then
                    Set t2 = MakeText(mS, pic.Left + pic.Width + 10, mY, PW - ML - (pic.Left + pic.Width + 10), prefix & cap, 13, True, RGB(20, 20, 20), 1)
                    If t2.Height > h Then h = t2.Height
                End If
                If mY + h <= PH - MB Or mY <= MT + 20 Or k = 2 Then
                    mY = mY + h + 6
                    Exit Sub
                End If
                pic.Delete
                t1.Delete
                If Not t2 Is Nothing Then t2.Delete
                NewPage
            Next k
            ' khong dan duoc hinh: ghi chu thay
            qText = n & ". " & prefix & IIf(Len(cap) > 0, cap & " ", "") & U("(xem hình ") & id & U(" trên màn chiếu)")
        End If
        Para qText, 13, True, 0, RGB(20, 20, 20)
    Else
        Para n & ". " & prefix & cell, 13, True, 0, RGB(20, 20, 20)
    End If
End Sub

Private Function Txt(ByVal cell As String) As String
    Dim id As Long, cap As String
    If ImgParse(cell, id, cap) Then
        If Len(cap) > 0 Then Txt = cap Else Txt = U("(hình ") & id & ")"
    Else
        Txt = cell
    End If
End Function

Private Function Dots(ByVal n As Long) As String
    Dots = String$(n, ".")
End Function

Private Function Letter(ByVal k As Long) As String
    Letter = Chr$(65 + k)
End Function

Private Function Shuffled(ByVal n As Long) As Long()
    Dim a() As Long, i As Long
    ReDim a(0 To n - 1)
    For i = 0 To n - 1
        a(i) = i
    Next i
    If n > 1 Then ShuffleLongs a
    Shuffled = a
End Function

Private Sub KeyLine(ByVal n As Long, ByVal text As String)
    Para n & ". " & text, 12, False, 0, RGB(20, 20, 20), 1, 3
End Sub

' ---------------------------------------------------------------------------
'  Hoi dap: cau hoi + dong tra loi
' ---------------------------------------------------------------------------
Private Sub QACols(ByVal g As String, ByRef q As Long, ByRef a As Long)
    q = 0: a = 1
    Select Case g
        Case "BANGO": q = 2: a = 3
        Case "KHOBAU": q = 1: a = 2
    End Select
End Sub

Private Function QAPrefix(ByVal g As String, ByVal r As Variant) As String
    Select Case g
        Case "BANGO"
            If Len(CellAt(r, 0)) > 0 Then QAPrefix = "[" & CellAt(r, 0) & " " & CellAt(r, 1) & "] "
        Case "KHOBAU"
            If Len(CellAt(r, 0)) > 0 Then QAPrefix = "[" & CellAt(r, 0) & "] "
    End Select
End Function

Private Sub SheetQA(ByVal g As String, ByVal rows As Collection, ByVal key As Boolean)
    Dim r As Variant, n As Long, q As Long, a As Long, ans As String
    QACols g, q, a
    If Not key Then Para U("Trả lời các câu hỏi sau:"), 12, False, 0, RGB(60, 60, 60), 1, 8
    For Each r In rows
        If Len(CellAt(r, q)) > 0 Then
            n = n + 1
            If key Then
                ans = Txt(CellAt(r, a))
                If Len(ans) = 0 Then ans = U("(giáo viên tự chấm)")
                KeyLine n, Txt(CellAt(r, q)) & "  " & ChrW(8594) & "  " & ans
            Else
                Question n, CellAt(r, q), QAPrefix(g, r)
                Para U("Trả lời: ") & Dots(95), 12, False, 18, RGB(110, 110, 110), 1, 12
            End If
        End If
    Next r
End Sub

' ---------------------------------------------------------------------------
'  Dung sai
' ---------------------------------------------------------------------------
Private Sub SheetTF(ByVal rows As Collection, ByVal key As Boolean)
    Dim r As Variant, n As Long, a As String, box As String
    box = ChrW(9633)
    If Not key Then Para U("Đánh dấu X vào ô Đúng hoặc Sai:"), 12, False, 0, RGB(60, 60, 60), 1, 8
    For Each r In rows
        If Len(CellAt(r, 0)) > 0 Then
            n = n + 1
            If key Then
                a = CellAt(r, 1)
                If Len(CellAt(r, 2)) > 0 Then a = a & " (" & CellAt(r, 2) & ")"
                KeyLine n, a
            Else
                Row2 n & ". " & Txt(CellAt(r, 0)), U("Đúng ") & box & U("    Sai ") & box, 0.76, 0, 13, 10
            End If
        End If
    Next r
End Sub

' ---------------------------------------------------------------------------
'  Trac nghiem A B C D
' ---------------------------------------------------------------------------
Private Sub Options4(ByRef t() As String, ByVal cnt As Long)
    Dim i As Long, longest As Long
    For i = 0 To cnt - 1
        If Len(t(i)) > longest Then longest = Len(t(i))
    Next i
    If longest <= 28 Then
        For i = 0 To cnt - 1 Step 2
            If i + 1 < cnt Then
                Row2 Letter(i) & ". " & t(i), Letter(i + 1) & ". " & t(i + 1), 0.5, 18
            Else
                Row2 Letter(i) & ". " & t(i), "", 0.5, 18
            End If
        Next i
    Else
        For i = 0 To cnt - 1
            Para Letter(i) & ". " & t(i), 12, False, 18, RGB(20, 20, 20), 1, 3
        Next i
    End If
    mY = mY + 8
End Sub

Private Sub SheetMC(ByVal g As String, ByVal rows As Collection, ByVal key As Boolean)
    Dim r As Variant, n As Long, i As Long, cnt As Long, t() As String, k As Long, a As String
    If Not key Then Para U("Khoanh tròn chữ cái trước đáp án đúng:"), 12, False, 0, RGB(60, 60, 60), 1, 8
    For Each r In rows
        If Len(CellAt(r, 0)) > 0 Then
            n = n + 1
            If key Then
                a = UCase$(Left$(CellAt(r, 5), 1))
                If Len(a) = 0 Then
                    a = U("(chưa ghi đáp án)")
                Else
                    k = Asc(a) - 65
                    If k >= 0 And k <= 3 Then a = a & ". " & Txt(CellAt(r, 1 + k))
                End If
                KeyLine n, a
            Else
                Question n, CellAt(r, 0)
                ReDim t(0 To 3)
                cnt = 0
                For i = 1 To 4
                    If Len(CellAt(r, i)) > 0 Then t(cnt) = Txt(CellAt(r, i)): cnt = cnt + 1
                Next i
                If cnt > 0 Then Options4 t, cnt
            End If
        End If
    Next r
End Sub

' ---------------------------------------------------------------------------
'  Hai that mot gia
' ---------------------------------------------------------------------------
Private Sub SheetHaiThat(ByVal rows As Collection, ByVal key As Boolean)
    Dim r As Variant, n As Long, i As Long, a As String
    If Not key Then Para U("Mỗi câu có 3 nhận định, 1 nhận định là giả. Khoanh tròn số của nhận định giả:"), 12, False, 0, RGB(60, 60, 60), 1, 8
    For Each r In rows
        If Len(CellAt(r, 0)) > 0 Then
            n = n + 1
            If key Then
                a = U("Nhận định giả: ") & CellAt(r, 3)
                If Len(CellAt(r, 4)) > 0 Then a = a & " (" & CellAt(r, 4) & ")"
                KeyLine n, a
            Else
                Para U("Câu ") & n, 13, True, 0, RGB(20, 20, 20), 1, 3
                For i = 0 To 2
                    Para (i + 1) & ". " & Txt(CellAt(r, i)), 12, False, 18, RGB(20, 20, 20), 1, 3
                Next i
                mY = mY + 8
            End If
        End If
    Next r
End Sub

' ---------------------------------------------------------------------------
'  Chon dap an dung trong cac lua chon (dap an dung o cot 1, sai o cot 2..)
' ---------------------------------------------------------------------------
Private Sub SheetChoice(ByVal g As String, ByVal rows As Collection, ByVal key As Boolean)
    Dim r As Variant, n As Long, i As Long, cnt As Long, t() As String, o() As String, ord() As Long, lastCol As Long
    lastCol = 4
    If g = "MECUNG" Then lastCol = 3
    If Not key Then
        If g = "DIENTU" Then
            Para U("Chọn từ đúng điền vào chỗ trống (khoanh tròn chữ cái):"), 12, False, 0, RGB(60, 60, 60), 1, 8
        Else
            Para U("Khoanh tròn chữ cái trước đáp án đúng:"), 12, False, 0, RGB(60, 60, 60), 1, 8
        End If
    End If
    For Each r In rows
        If Len(CellAt(r, 0)) > 0 And Len(CellAt(r, 1)) > 0 Then
            n = n + 1
            ReDim o(0 To 3)
            cnt = 0
            For i = 1 To lastCol
                If Len(CellAt(r, i)) > 0 And cnt < 4 Then o(cnt) = Txt(CellAt(r, i)): cnt = cnt + 1
            Next i
            ' Thu tu tron co dinh theo so cau de phieu va dap an khop nhau
            ReDim ord(0 To cnt - 1)
            For i = 0 To cnt - 1
                ord(i) = (i + n) Mod cnt
            Next i
            If key Then
                For i = 0 To cnt - 1
                    If ord(i) = 0 Then KeyLine n, Letter(i) & ". " & o(0)
                Next i
            Else
                Question n, CellAt(r, 0)
                ReDim t(0 To 3)
                For i = 0 To cnt - 1
                    t(i) = o(ord(i))
                Next i
                Options4 t, cnt
            End If
        End If
    Next r
End Sub

' ---------------------------------------------------------------------------
'  O chu
' ---------------------------------------------------------------------------
Private Function Boxes(ByVal n As Long) As String
    Dim i As Long, s As String
    For i = 1 To n
        s = s & ChrW(9633) & " "
    Next i
    Boxes = RTrim$(s)
End Function

Private Sub SheetOChu(ByVal rows As Collection, ByVal key As Boolean)
    Dim r As Variant, n As Long, w As String, p As Long, kw As String, ok As Boolean
    ok = True
    If Not key Then Para U("Đọc gợi ý, viết đáp án vào các ô (mỗi ô một chữ cái). Chữ ở ô thứ ... ghép lại thành từ khóa."), 12, False, 0, RGB(60, 60, 60), 1, 8
    For Each r In rows
        w = Replace(CellAt(r, 1), " ", "")
        If Len(w) > 0 Then
            n = n + 1
            p = Val(CellAt(r, 2))
            If p >= 1 And p <= Len(w) Then kw = kw & Mid$(w, p, 1) Else ok = False
            If key Then
                KeyLine n, UCase$(w)
            Else
                Para n & ". " & Txt(CellAt(r, 0)) & "  (" & Len(w) & U(" chữ cái") & IIf(p >= 1 And p <= Len(w), U(", chữ khóa ở ô thứ ") & p, "") & ")", 13, True, 0, RGB(20, 20, 20), 1, 3
                Para Boxes(Len(w)), 20, False, 18, RGB(60, 60, 60), 1, 10
            End If
        End If
    Next r
    If ok And Len(kw) > 0 Then
        If key Then
            Para U("Từ khóa: ") & UCase$(kw), 13, True, 0, RGB(183, 28, 28), 1, 6
        Else
            mY = mY + 6
            Para U("Từ khóa: ") & Boxes(Len(kw)), 20, True, 0, RGB(183, 28, 28), 1, 6
        End If
    End If
End Sub

' ---------------------------------------------------------------------------
'  Xep chu / Doan chu
' ---------------------------------------------------------------------------
Private Function Scramble(ByVal w As String) As String
    Dim ch() As String, i As Long, n As Long, a() As Long, s As String, tries As Long, plainW As String
    plainW = UCase$(Replace(w, " ", ""))
    n = Len(plainW)
    If n < 2 Then Scramble = plainW: Exit Function
    ReDim ch(0 To n - 1)
    For i = 1 To n
        ch(i - 1) = Mid$(plainW, i, 1)
    Next i
    Do
        a = Shuffled(n)
        s = ""
        For i = 0 To n - 1
            s = s & ch(a(i))
        Next i
        tries = tries + 1
    Loop While s = plainW And tries < 8
    For i = 1 To n
        Scramble = Scramble & Mid$(s, i, 1) & IIf(i < n, " / ", "")
    Next i
End Function

Private Function Blanks(ByVal w As String) As String
    Dim i As Long, s As String
    For i = 1 To Len(w)
        If Mid$(w, i, 1) = " " Then s = s & "   " Else s = s & "_ "
    Next i
    Blanks = RTrim$(s)
End Function

Private Sub SheetWord(ByVal kind As String, ByVal rows As Collection, ByVal key As Boolean)
    Dim r As Variant, n As Long, w As String, h As String
    If Not key Then
        If kind = "XEPCHU" Then
            Para U("Sắp xếp các chữ cái thành từ đúng:"), 12, False, 0, RGB(60, 60, 60), 1, 8
        Else
            Para U("Đọc gợi ý, điền chữ cái vào chỗ trống để được từ đúng:"), 12, False, 0, RGB(60, 60, 60), 1, 8
        End If
    End If
    For Each r In rows
        w = CellAt(r, 0)
        If Len(w) > 0 Then
            n = n + 1
            h = Txt(CellAt(r, 1))
            If key Then
                KeyLine n, UCase$(w)
            ElseIf kind = "XEPCHU" Then
                Para n & ". " & Scramble(w) & IIf(Len(h) > 0, U("   (gợi ý: ") & h & ")", ""), 13, True, 0, RGB(20, 20, 20), 1, 3
                Para U("Từ đúng: ") & Dots(60), 12, False, 18, RGB(110, 110, 110), 1, 12
            Else
                Para n & ". " & IIf(Len(h) > 0, h, U("Từ bí ẩn")), 13, True, 0, RGB(20, 20, 20), 1, 3
                Para Blanks(w), 18, False, 18, RGB(60, 60, 60), 1, 12
            End If
        End If
    Next r
End Sub

' ---------------------------------------------------------------------------
'  Noi cap: cot trai danh so, cot phai danh chu cai da tron
' ---------------------------------------------------------------------------
Private Sub SheetPair(ByVal rows As Collection, ByVal key As Boolean)
    Dim r As Variant, n As Long, i As Long, la() As String, rb() As String, ord() As Long, s As String
    For Each r In rows
        If Len(CellAt(r, 0)) > 0 And Len(CellAt(r, 1)) > 0 Then n = n + 1
    Next r
    If n = 0 Then Exit Sub
    ReDim la(0 To n - 1): ReDim rb(0 To n - 1)
    i = 0
    For Each r In rows
        If Len(CellAt(r, 0)) > 0 And Len(CellAt(r, 1)) > 0 Then
            la(i) = Txt(CellAt(r, 0)): rb(i) = Txt(CellAt(r, 1)): i = i + 1
        End If
    Next r
    ' Thu tu cot phai co dinh (dich vong) de phieu va dap an khop nhau
    ReDim ord(0 To n - 1)
    For i = 0 To n - 1
        ord(i) = (i * 3 + 1) Mod n
    Next i
    If Not FullPerm(ord, n) Then
        For i = 0 To n - 1
            ord(i) = (i + 1) Mod n
        Next i
    End If
    If key Then
        For i = 0 To n - 1
            s = s & (i + 1) & " - " & LCase$(Letter(PosIn(ord, i, n)))
            If i < n - 1 Then s = s & ",   "
        Next i
        Para s, 13, True, 0, RGB(20, 20, 20), 1, 8
        For i = 0 To n - 1
            KeyLine i + 1, la(i) & "  " & ChrW(8594) & "  " & rb(i)
        Next i
    Else
        Para U("Nối mỗi ô bên trái với ô phù hợp bên phải (ghi chữ cái vào chỗ chấm):"), 12, False, 0, RGB(60, 60, 60), 1, 10
        For i = 0 To n - 1
            Row2 (i + 1) & ". " & la(i) & "   ......", LCase$(Letter(i)) & ". " & rb(ord(i)), 0.5, 0, 13, 10
        Next i
    End If
End Sub

Private Function FullPerm(ByRef ord() As Long, ByVal n As Long) As Boolean
    Dim seen() As Boolean, i As Long
    ReDim seen(0 To n - 1)
    For i = 0 To n - 1
        If seen(ord(i)) Then Exit Function
        seen(ord(i)) = True
    Next i
    FullPerm = True
End Function

Private Function PosIn(ByRef ord() As Long, ByVal v As Long, ByVal n As Long) As Long
    Dim i As Long
    For i = 0 To n - 1
        If ord(i) = v Then PosIn = i: Exit Function
    Next i
End Function

' ---------------------------------------------------------------------------
'  Phan loai
' ---------------------------------------------------------------------------
Private Sub SheetGroup(ByVal rows As Collection, ByVal key As Boolean)
    Dim r As Variant, groups As New Collection, gname As Variant, items As String, s As String, found As Boolean, k As Long
    For Each r In rows
        If Len(CellAt(r, 1)) > 0 Then
            found = False
            For Each gname In groups
                If CStr(gname) = CellAt(r, 1) Then found = True
            Next gname
            If Not found Then groups.Add CellAt(r, 1)
        End If
    Next r
    If key Then
        For Each gname In groups
            s = ""
            For Each r In rows
                If CellAt(r, 1) = CStr(gname) And Len(CellAt(r, 0)) > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & Txt(CellAt(r, 0))
            Next r
            Para CStr(gname) & ": " & s, 13, False, 0, RGB(20, 20, 20), 1, 6
        Next gname
    Else
        Para U("Xếp các mục sau vào đúng nhóm (viết vào dòng của nhóm):"), 12, False, 0, RGB(60, 60, 60), 1, 8
        ' tron thu tu muc theo chieu dai de khong lo nhom
        For Each r In rows
            If Len(CellAt(r, 0)) > 0 Then
                k = k + 1
                If k Mod 2 = 1 Then items = items & IIf(Len(items) > 0, "     ", "") & Txt(CellAt(r, 0)) Else items = Txt(CellAt(r, 0)) & IIf(Len(items) > 0, "     ", "") & items
            End If
        Next r
        Para items, 13, True, 12, RGB(20, 20, 20), 2, 14
        For Each gname In groups
            Para CStr(gname) & ":", 13, True, 0, RGB(20, 20, 20), 1, 2
            Para Dots(110), 12, False, 12, RGB(110, 110, 110), 1, 2
            Para Dots(110), 12, False, 12, RGB(110, 110, 110), 1, 10
        Next gname
    End If
End Sub

' ---------------------------------------------------------------------------
'  Sap xep thu tu
' ---------------------------------------------------------------------------
Private Sub SheetOrder(ByVal rows As Collection, ByVal key As Boolean)
    Dim r As Variant, n As Long, i As Long, it() As String, ord() As Long, s As String
    For Each r In rows
        If Len(CellAt(r, 0)) > 0 Then n = n + 1
    Next r
    If n = 0 Then Exit Sub
    ReDim it(0 To n - 1)
    For Each r In rows
        If Len(CellAt(r, 0)) > 0 Then it(i) = Txt(CellAt(r, 0)): i = i + 1
    Next r
    ReDim ord(0 To n - 1)
    For i = 0 To n - 1
        ord(i) = (i * 3 + 2) Mod n
    Next i
    If Not FullPerm(ord, n) Then
        For i = 0 To n - 1
            ord(i) = n - 1 - i
        Next i
    End If
    If key Then
        For i = 0 To n - 1
            s = s & LCase$(Letter(PosIn(ord, i, n))) & IIf(i < n - 1, " " & ChrW(8594) & " ", "")
        Next i
        Para U("Thứ tự đúng: ") & s, 13, True, 0, RGB(20, 20, 20), 1, 8
        For i = 0 To n - 1
            KeyLine i + 1, it(i)
        Next i
    Else
        Para U("Sắp xếp các mục sau theo đúng thứ tự (ghi chữ cái):"), 12, False, 0, RGB(60, 60, 60), 1, 8
        For i = 0 To n - 1
            Para LCase$(Letter(i)) & ". " & it(ord(i)), 13, False, 12, RGB(20, 20, 20), 1, 4
        Next i
        mY = mY + 10
        Para U("Thứ tự đúng: ") & Dots(80), 13, True, 0, RGB(20, 20, 20), 1, 6
    End If
End Sub
