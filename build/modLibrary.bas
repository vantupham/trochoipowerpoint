Attribute VB_Name = "modLibrary"
' ===========================================================================
'  Tro choi lop hoc - Giai doan 2: Doi tro, Thu vien noi dung, Nhap Excel/CSV
' ===========================================================================
Option Explicit

' ---------------------------------------------------------------------------
'  Ribbon callbacks
' ---------------------------------------------------------------------------
Public Sub CLG_OnSwitch(control As Object)
    On Error GoTo fail
    SwitchGame control.Tag
    Exit Sub
fail:
    Say U("Kh\u00f4ng \u0111\u1ed5i \u0111\u01b0\u1ee3c tr\u00f2: ") & Err.Description, 16
End Sub

Public Sub CLG_OnLibSave(control As Object)
    On Error GoTo fail
    LibrarySave
    Exit Sub
fail:
    Say U("Kh\u00f4ng l\u01b0u \u0111\u01b0\u1ee3c v\u00e0o th\u01b0 vi\u1ec7n: ") & Err.Description, 16
End Sub

Public Sub CLG_OnLibOpen(control As Object)
    On Error GoTo fail
    LibraryOpen
    Exit Sub
fail:
    Say U("Kh\u00f4ng m\u1edf \u0111\u01b0\u1ee3c t\u1eeb th\u01b0 vi\u1ec7n: ") & Err.Description, 16
End Sub

Public Sub CLG_OnLibFolder(control As Object)
    On Error GoTo fail
    CreateObject("Shell.Application").Open CVar(LibFolder())
    Exit Sub
fail:
    Say U("Kh\u00f4ng m\u1edf \u0111\u01b0\u1ee3c th\u01b0 m\u1ee5c th\u01b0 vi\u1ec7n: ") & Err.Description, 16
End Sub

Public Sub CLG_OnImport(control As Object)
    On Error GoTo fail
    ImportData
    Exit Sub
fail:
    Say U("Kh\u00f4ng nh\u1eadp \u0111\u01b0\u1ee3c d\u1eef li\u1ec7u: ") & Err.Description, 16
End Sub

Public Sub CLG_OnSample(control As Object)
    On Error GoTo fail
    OpenSampleWorkbook
    Exit Sub
fail:
    Say U("Kh\u00f4ng m\u1edf \u0111\u01b0\u1ee3c file Excel m\u1eabu: ") & Err.Description, 16
End Sub

' Lay slide nhap lieu dang chon, bao loi neu khong co
Public Function NeedInputSlide(ByVal action As String) As Slide
    Dim s As Slide
    If ActiveWindow Is Nothing Then
        Say U("H\u00e3y m\u1edf m\u1ed9t b\u00e0i tr\u00ecnh chi\u1ebfu tr\u01b0\u1edbc."), 48
        Exit Function
    End If
    Set s = FindInputSlide()
    If s Is Nothing Then
        Say U("H\u00e3y ch\u1ecdn slide nh\u1eadp li\u1ec7u ho\u1eb7c m\u1ed9t slide c\u1ee7a tr\u00f2 ch\u01a1i r\u1ed3i b\u1ea5m ") & action & ".", 48
        Exit Function
    End If
    If FindTable(s, "DATA") Is Nothing Or FindTable(s, "OPTS") Is Nothing Then
        Say U("Slide nh\u1eadp li\u1ec7u n\u00e0y b\u1ecb thi\u1ebfu b\u1ea3ng. H\u00e3y t\u1ea1o l\u1ea1i tr\u00f2 ch\u01a1i t\u1eeb th\u1ebb Tr\u00f2 ch\u01a1i l\u1edbp h\u1ecdc."), 16
        Exit Function
    End If
    Set NeedInputSlide = s
End Function

' Chep anh bi an (tro Manh ghep) sang slide moi
Private Sub CopyPicture(ByVal fromS As Slide, ByVal toS As Slide)
    Dim pic As Shape
    Set pic = FindPicture(fromS)
    If pic Is Nothing Then Exit Sub
    On Error Resume Next
    pic.Copy
    toS.Shapes.Paste
End Sub

' ---------------------------------------------------------------------------
'  DOI TRO: chuyen noi dung sang tro khac
' ---------------------------------------------------------------------------
'  Moi cot cua moi tro co mot "khoa" chuan:
'   Q cau hoi/ve truoc, A dap an/ve sau, I muc don, TF dung-sai, E giai thich,
'   OA..OD lua chon, KEY dap an A-D, GIFT phan qua, N vi tri chu khoa,
'   TOPIC chu de, PTS diem, SEC so giay, W1..W3 tu sai, G nhom
Public Function GameKeys(ByVal g As String) As Variant
    Select Case g
        Case "DUNGSAI": GameKeys = Array("Q", "TF", "E")
        Case "LOAITRU": GameKeys = Array("Q", "OA", "OB", "OC", "OD", "KEY")
        Case "HOPQUA": GameKeys = Array("Q", "A", "GIFT")
        Case "OCHU": GameKeys = Array("Q", "A", "N")
        Case "MANHGHEP", "LATTHE", "LATCAP", "NOICAP", "THEGHINHO", "HAIQUA": GameKeys = Array("Q", "A")
        Case "BANGO": GameKeys = Array("TOPIC", "PTS", "Q", "A")
        Case "NHANH": GameKeys = Array("Q", "A", "SEC")
        Case "XEPCHU", "DOANCHU": GameKeys = Array("A", "Q")
        Case "DIENTU", "CHOTHUAN": GameKeys = Array("Q", "A", "W1", "W2", "W3")
        Case "PHANLOAI": GameKeys = Array("I", "G")
        Case "DOHINH", "NEMBONG": GameKeys = Array("Q", "OA", "OB", "OC", "OD", "KEY")
        Case "LEOTHANG": GameKeys = Array("Q", "OA", "OB", "OC", "OD", "KEY", "PTS")
        Case "HAITHAT": GameKeys = Array("I", "X2", "X3", "X4", "E")
        Case "MECUNG": GameKeys = Array("Q", "A", "W1", "W2")
        Case "KHOBAU": GameKeys = Array("TOPIC", "Q", "A")
        Case "MATTHU": GameKeys = Array("A", "X1", "Q")
        Case "HINHGIONG": GameKeys = Array("Q", "A", "W1", "W2", "W3")
        Case "GHEPBONG": GameKeys = Array("I", "X1")
        Case "DEMSO": GameKeys = Array("I", "X1", "X2", "X3")
        Case "BIENMAT": GameKeys = Array("I", "X2", "X3", "X4", "X5", "X6")
        Case "NHANBIET": GameKeys = Array("Q", "A", "W1", "W2", "W3")
        Case "NGHETIENG": GameKeys = Array("X1", "A", "W1", "W2")
        Case "DIEMKHAC": GameKeys = Array("X1", "X2", "X3")
        Case "GANNHAN": GameKeys = Array("A")
        Case "KEOCO", "TRONGCAY", "COONTAP": GameKeys = Array("Q", "A")
        Case "THOATHIEM": GameKeys = Array("Q", "X1", "X2")
        Case "TIMTU": GameKeys = Array("A", "Q")
        Case "GHEPTRANH": GameKeys = Array("I", "A", "X2")
        Case "CANBANG": GameKeys = Array("I", "N", "X1")
        Case "DICHO": GameKeys = Array("I", "PTS")
        Case "TRUCTG": GameKeys = Array("I", "X1")
        Case "CONGCU": GameKeys = Array("I")
        Case Else: GameKeys = Array("I")
    End Select
End Function

Private Function KeyIdx(ByVal keys As Variant, ByVal k As String) As Long
    Dim i As Long
    KeyIdx = -1
    For i = 0 To UBound(keys)
        If keys(i) = k Then KeyIdx = i: Exit Function
    Next i
End Function

Private Function Pick(ByVal row As Variant, ByVal keys As Variant, ByVal k As String) As String
    Dim i As Long
    i = KeyIdx(keys, k)
    If i >= 0 Then Pick = CellAt(row, i)
End Function

' Dap an cua mot dong theo tro nguon (lay tu A, lua chon dung, Dung/Sai)
Private Function AnswerOf(ByVal row As Variant, ByVal keys As Variant) As String
    Dim v As String, letter As String
    v = Pick(row, keys, "A")
    If Len(v) = 0 Then
        letter = UCase$(Left$(Pick(row, keys, "KEY"), 1))
        If Len(letter) = 1 And InStr("ABCD", letter) > 0 Then v = Pick(row, keys, "O" & letter)
    End If
    If Len(v) = 0 Then v = Pick(row, keys, "TF")
    AnswerOf = v
End Function

' Cac lua chon sai co san trong dong (Trac nghiem: lua chon khac dap an; Dien tu: tu sai)
Private Function OwnWrong(ByVal row As Variant, ByVal keys As Variant) As Collection
    Dim c As New Collection, k As Variant, letter As String, v As String
    letter = UCase$(Left$(Pick(row, keys, "KEY"), 1))
    For Each k In Array("OA", "OB", "OC", "OD")
        v = Pick(row, keys, CStr(k))
        If Len(v) > 0 And Right$(CStr(k), 1) <> letter Then c.Add v
    Next k
    For Each k In Array("W1", "W2", "W3")
        v = Pick(row, keys, CStr(k))
        If Len(v) > 0 Then c.Add v
    Next k
    Set OwnWrong = c
End Function

' Them mot phuong an nhieu neu chua co va khac dap an dung (toi da 3)
Private Sub AddDistract(ByRef distract() As String, ByRef nd As Long, ByVal v As String, ByVal correct As String)
    Dim j As Long
    If nd >= 3 Or Len(v) = 0 Then Exit Sub
    If Norm(v) = Norm(correct) Then Exit Sub
    For j = 0 To nd - 1
        If Norm(distract(j)) = Norm(v) Then Exit Sub
    Next j
    distract(nd) = v
    nd = nd + 1
End Sub

Public Function ConvertRows(ByVal rows As Collection, ByVal oldG As String, ByVal newG As String) As Collection
    Dim srcK As Variant, dstK As Variant, out As New Collection, answers() As String
    Dim r As Variant, i As Long, j As Long, k As Long, n As Long, nd As Long, pos As Long
    Dim arr() As String, v As String, key As String, srcHasQA As Boolean, iTarget As String
    Dim distract() As String, cand() As Long, topicCount As New Collection, tc As Long, w As Variant

    srcK = GameKeys(oldG)
    dstK = GameKeys(newG)
    n = rows.Count
    If n = 0 Then Set ConvertRows = out: Exit Function
    srcHasQA = (KeyIdx(srcK, "Q") >= 0 Or KeyIdx(srcK, "A") >= 0)
    ' Tro nguon chi co mot cot (I): dua vao cot dau tien la Q hoac A cua tro dich
    iTarget = ""
    For k = 0 To UBound(dstK)
        If dstK(k) = "Q" Or dstK(k) = "A" Then iTarget = dstK(k): Exit For
    Next k

    ReDim answers(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        answers(i) = AnswerOf(r, srcK)
    Next r

    Randomize
    i = 0
    For Each r In rows
        i = i + 1
        ReDim arr(0 To UBound(dstK))
        ' Phuong an nhieu (tu sai / lua chon sai): uu tien lua chon sai cua chinh dong do,
        ' sau do lay dap an cua cac dong khac
        nd = 0
        ReDim distract(0 To 2)
        For Each w In OwnWrong(r, srcK)
            AddDistract distract, nd, CStr(w), answers(i)
        Next w
        If n > 1 And nd < 3 Then
            ReDim cand(0 To n - 2)
            k = 0
            For j = 1 To n
                If j <> i Then cand(k) = j: k = k + 1
            Next j
            ShuffleLongs cand
            For j = 0 To UBound(cand)
                AddDistract distract, nd, answers(cand(j)), answers(i)
                If nd = 3 Then Exit For
            Next j
        End If

        For k = 0 To UBound(dstK)
            key = dstK(k)
            v = Pick(r, srcK, key)
            If Len(v) = 0 Then
                Select Case key
                    Case "Q"
                        If Not srcHasQA And iTarget = "Q" Then v = Pick(r, srcK, "I")
                    Case "A"
                        v = answers(i)
                        If Len(v) = 0 And Not srcHasQA And iTarget = "A" Then v = Pick(r, srcK, "I")
                    Case "I"
                        v = Pick(r, srcK, "Q")
                        If Len(v) = 0 Then v = Pick(r, srcK, "A")
                    Case "G": v = Pick(r, srcK, "TOPIC")
                    Case "TOPIC": v = Pick(r, srcK, "G")
                    Case "W1": v = distract(0)
                    Case "W2": v = distract(1)
                    Case "W3": v = distract(2)
                    Case "N": v = "1"
                    Case "TF"
                        If Norm(answers(i)) = Norm(U("\u0111\u00fang")) Or Norm(answers(i)) = Norm(U("sai")) Then v = answers(i)
                End Select
            End If
            arr(k) = v
        Next k

        ' Trac nghiem: dat dap an dung vao vi tri ngau nhien giua cac phuong an nhieu
        If (newG = "LOAITRU" Or newG = "DOHINH" Or newG = "LEOTHANG") And KeyIdx(srcK, "OA") < 0 Then
            pos = Int(Rnd() * (nd + 1))
            arr(1) = "": arr(2) = "": arr(3) = "": arr(4) = ""
            k = 0
            For j = 0 To nd
                If j = pos Then
                    arr(1 + j) = answers(i)
                Else
                    arr(1 + j) = distract(k): k = k + 1
                End If
            Next j
            arr(5) = Mid$("ABCD", pos + 1, 1)
        End If
        ' Bang o diem: tu danh diem 100, 200... theo chu de
        If newG = "BANGO" And Len(arr(1)) = 0 Then
            v = Norm(arr(0))
            If Len(v) = 0 Then v = "-"
            tc = 0
            On Error Resume Next
            tc = topicCount(v)
            topicCount.Remove v
            On Error GoTo 0
            tc = tc + 1
            topicCount.Add tc, v
            arr(1) = CStr(100 * (((tc - 1) Mod 5) + 1))
        End If
        out.Add arr
    Next r
    Set ConvertRows = out
End Function

Public Sub SwitchGame(ByVal newG As String)
    Dim inS As Slide, ns As Slide, oldG As String, oldId As String, idx As Long
    Dim rows As Collection, opts As Variant, newRows As Collection, newOpts(0 To 1) As String

    Set inS = NeedInputSlide(U("\u0110\u1ed5i tr\u00f2"))
    If inS Is Nothing Then Exit Sub
    oldG = inS.Tags(TAG_GAME)
    If oldG = newG Then
        Say U("Tr\u00f2 ch\u01a1i \u0111ang ch\u1ecdn \u0111\u00e3 l\u00e0 ") & GameTitle(newG) & ".", 64
        Exit Sub
    End If
    Set rows = ReadRows(FindTable(inS, "DATA").Table)
    opts = ReadOpts(FindTable(inS, "OPTS").Table)
    If Not AskYesNo(U("\u0110\u1ed5i tr\u00f2 ") & GameTitle(oldG) & U(" th\u00e0nh ") & GameTitle(newG) & "?" & vbCr & vbCr & _
                    U("N\u1ed9i dung \u0111\u01b0\u1ee3c gi\u1eef l\u1ea1i v\u00e0 chuy\u1ec3n sang c\u1ed9t t\u01b0\u01a1ng \u1ee9ng. C\u00e1c slide c\u1ee7a tr\u00f2 c\u0169 s\u1ebd \u0111\u01b0\u1ee3c thay b\u1eb1ng tr\u00f2 m\u1edbi.")) Then Exit Sub

    Set newRows = ConvertRows(rows, oldG, newG)
    newOpts(0) = CStr(opts(0))
    If Len(newOpts(0)) = 0 Or newOpts(0) = GameTitle(oldG) Then newOpts(0) = GameTitle(newG)
    newOpts(1) = CStr(opts(1))
    oldId = inS.Tags(TAG_ID)
    idx = inS.SlideIndex
    Set ns = BuildInputSlide(newG, idx, newRows, newOpts, "")
    If Len(inS.Tags(TAG_CFG)) > 0 Then ns.Tags.Add TAG_CFG, inS.Tags(TAG_CFG)
    If newG = "MANHGHEP" Or newG = "GANNHAN" Or newG = "LATCAP" Then CopyPicture inS, ns
    ImgCarry inS, ns
    DeleteSlidesById oldId
    inS.Delete
    ActiveWindow.View.GotoSlide ns.SlideIndex
    ' Thu tao ngay; neu noi dung chua hop le se bao de giao vien sua tren slide nhap lieu
    GenerateGame
End Sub

' ---------------------------------------------------------------------------
'  THU VIEN NOI DUNG (.tcl, van ban UTF-8)
'   Dong 1: TCL1 / Dong 2: ma tro / Dong 3: tuy chon (tab) / Tu dong 4: noi dung (tab)
' ---------------------------------------------------------------------------
Public Function LibFolder() As String
    Dim fso As Object, p As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    p = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    On Error GoTo 0
    If Len(p) = 0 Then p = Environ$("USERPROFILE") & "\Documents"
    p = p & "\TroChoiLopHoc"
    If Not fso.FolderExists(p) Then fso.CreateFolder p
    LibFolder = p
End Function

Private Function Esc(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    Esc = s
End Function

Private Function Unesc(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    i = 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = "\" And i < Len(s) Then
            Select Case Mid$(s, i + 1, 1)
                Case "n": out = out & vbCr
                Case "t": out = out & vbTab
                Case Else: out = out & Mid$(s, i + 1, 1)
            End Select
            i = i + 2
        Else
            out = out & ch
            i = i + 1
        End If
    Loop
    Unesc = out
End Function

Private Function SafeFileName(ByVal s As String) As String
    Dim bad As Variant, b As Variant
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbCr, vbLf, vbTab)
    For Each b In bad
        s = Replace(s, CStr(b), " ")
    Next b
    s = Trim$(s)
    If Len(s) > 80 Then s = Left$(s, 80)
    If Len(s) = 0 Then s = "TroChoi"
    SafeFileName = s
End Function

Public Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.SaveToFile path, 2
    st.Close
End Sub

Private Function ReadBytes(ByVal path As String) As Byte()
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.LoadFromFile path
    ReadBytes = st.Read
    st.Close
End Function

' Kiem tra day byte co phai UTF-8 hop le
Private Function IsUtf8(ByRef b() As Byte) As Boolean
    Dim i As Long, n As Long, c As Long, k As Long
    On Error GoTo bad
    i = LBound(b)
    Do While i <= UBound(b)
        c = b(i)
        If c < &H80 Then
            n = 0
        ElseIf (c And &HE0) = &HC0 Then
            n = 1
        ElseIf (c And &HF0) = &HE0 Then
            n = 2
        ElseIf (c And &HF8) = &HF0 Then
            n = 3
        Else
            Exit Function
        End If
        For k = 1 To n
            If i + k > UBound(b) Then Exit Function
            If (b(i + k) And &HC0) <> &H80 Then Exit Function
        Next k
        i = i + n + 1
    Loop
    IsUtf8 = True
    Exit Function
bad:
    IsUtf8 = False
End Function

' Doc file van ban: UTF-8 (co/khong BOM), UTF-16, hoac ANSI tieng Viet (Windows-1258)
Public Function ReadTextAuto(ByVal path As String) As String
    Dim b() As Byte, cs As String, st As Object, txt As String
    b = ReadBytes(path)
    cs = "utf-8"
    If UBound(b) >= 1 Then
        If (b(0) = &HFF And b(1) = &HFE) Or (b(0) = &HFE And b(1) = &HFF) Then
            cs = "unicode"
        ElseIf Not IsUtf8(b) Then
            cs = "windows-1258"
        End If
    End If
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = cs
    st.Open
    st.LoadFromFile path
    txt = st.ReadText
    st.Close
    If Len(txt) > 0 Then
        If AscW(Left$(txt, 1)) = &HFEFF Then txt = Mid$(txt, 2)
    End If
    ReadTextAuto = txt
End Function

Public Sub LibrarySave()
    Dim inS As Slide, g As String, rows As Collection, opts As Variant, r As Variant
    Dim fso As Object, path As String, title As String, txt As String, i As Long, ln1 As String

    Set inS = NeedInputSlide(U("L\u01b0u v\u00e0o th\u01b0 vi\u1ec7n"))
    If inS Is Nothing Then Exit Sub
    g = inS.Tags(TAG_GAME)
    Set rows = ReadRows(FindTable(inS, "DATA").Table)
    opts = ReadOpts(FindTable(inS, "OPTS").Table)
    If rows.Count = 0 Then
        Say U("B\u1ea3ng nh\u1eadp li\u1ec7u \u0111ang tr\u1ed1ng, ch\u01b0a c\u00f3 g\u00ec \u0111\u1ec3 l\u01b0u."), 48
        Exit Sub
    End If
    title = CStr(opts(0))
    If Len(title) = 0 Then title = GameTitle(g)

    Set fso = CreateObject("Scripting.FileSystemObject")
    path = LibFolder() & "\" & SafeFileName(title) & ".tcl"
    If fso.FileExists(path) Then
        If Not AskYesNo(U("Trong th\u01b0 vi\u1ec7n \u0111\u00e3 c\u00f3 b\u1ed9 n\u1ed9i dung t\u00ean """) & SafeFileName(title) & U(""". Ghi \u0111\u00e8?") & vbCr & vbCr & _
                        U("Ch\u1ecdn No \u0111\u1ec3 l\u01b0u th\u00e0nh m\u1ed9t b\u1ea3n m\u1edbi.")) Then
            i = 2
            Do While fso.FileExists(LibFolder() & "\" & SafeFileName(title) & " (" & i & ").tcl")
                i = i + 1
            Loop
            path = LibFolder() & "\" & SafeFileName(title) & " (" & i & ").tcl"
        End If
    End If

    txt = "TCL1" & vbCrLf & g & vbCrLf
    ln1 = ""
    For i = 0 To UBound(opts)
        If i > 0 Then ln1 = ln1 & vbTab
        ln1 = ln1 & Esc(CStr(opts(i)))
    Next i
    txt = txt & ln1 & vbCrLf
    For Each r In rows
        ln1 = ""
        For i = 0 To UBound(r)
            If i > 0 Then ln1 = ln1 & vbTab
            ln1 = ln1 & Esc(CStr(r(i)))
        Next i
        txt = txt & ln1 & vbCrLf
    Next r
    ' Hinh anh dung trong bang: luu kem trong file (base64)
    txt = txt & ImgLibLines(rows)
    ' Tuy chinh (phong, co chu, ngon ngu, nhan) di kem bo noi dung
    If Len(inS.Tags(TAG_CFG)) > 0 Then txt = txt & "#CFG" & vbTab & Esc(inS.Tags(TAG_CFG)) & vbCrLf
    ' Ban 2.2: anh nen, logo cua Giao dien cua toi di kem mau
    txt = txt & LookFileLines(inS.Tags(TAG_CFG))
    WriteUtf8 path, txt
    Say U("\u0110\u00e3 l\u01b0u v\u00e0o th\u01b0 vi\u1ec7n:") & vbCr & path & vbCr & vbCr & _
        U("C\u00f3 th\u1ec3 g\u1eedi file .tcl n\u00e0y cho \u0111\u1ed3ng nghi\u1ec7p. M\u1edf l\u1ea1i b\u1eb1ng Th\u01b0 vi\u1ec7n > M\u1edf t\u1eeb th\u01b0 vi\u1ec7n."), 64
End Sub

Private Function PickFile(ByVal title As String, ByVal filterName As String, ByVal filterExt As String, ByVal startDir As String) As String
    Dim fd As Object
    Set fd = Application.FileDialog(3)    ' msoFileDialogFilePicker
    With fd
        .Title = title
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add filterName, filterExt
        If Len(startDir) > 0 Then .InitialFileName = startDir & "\"
        If .Show = -1 Then PickFile = .SelectedItems(1)
    End With
End Function

Public Sub LibraryOpen()
    Dim path As String, txt As String, lns As Variant, i As Long, g As String
    Dim opts As Variant, rows As New Collection, parts As Variant, arr() As String, k As Long
    Dim cur As Slide, idx As Long, ns As Slide, imgs As New Collection, cfgTxt As String, looks As New Collection, lk As Variant

    If ActiveWindow Is Nothing Then
        Say U("H\u00e3y m\u1edf m\u1ed9t b\u00e0i tr\u00ecnh chi\u1ebfu tr\u01b0\u1edbc."), 48
        Exit Sub
    End If
    path = PickFile(U("M\u1edf b\u1ed9 n\u1ed9i dung tr\u00f2 ch\u01a1i"), U("Tr\u00f2 ch\u01a1i l\u1edbp h\u1ecdc"), "*.tcl", LibFolder())
    If Len(path) = 0 Then Exit Sub
    txt = ReadTextAuto(path)
    txt = Replace(txt, vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    lns = Split(txt, vbLf)
    If UBound(lns) < 2 Then GoTo badFile
    If Trim$(lns(0)) <> "TCL1" Then GoTo badFile
    g = Trim$(lns(1))
    If Not IsKnownGame(g) Then GoTo badFile
    parts = Split(lns(2), vbTab)
    ReDim arr(0 To UBound(parts))
    For k = 0 To UBound(parts)
        arr(k) = Unesc(CStr(parts(k)))
    Next k
    opts = arr
    For i = 3 To UBound(lns)
        If Left$(lns(i), 5) = "#IMG" & vbTab Then
            imgs.Add lns(i)
        ElseIf Left$(lns(i), 5) = "#CFG" & vbTab Then
            cfgTxt = Replace(Unesc(Mid$(lns(i), 6)), vbCr, vbLf)
        ElseIf Left$(lns(i), 6) = "#LOOK" & vbTab Then
            looks.Add lns(i)
        ElseIf Len(Trim$(Replace(lns(i), vbTab, ""))) > 0 Then
            parts = Split(lns(i), vbTab)
            ReDim arr(0 To UBound(parts))
            For k = 0 To UBound(parts)
                arr(k) = Unesc(CStr(parts(k)))
            Next k
            rows.Add arr
        End If
    Next i

    Set cur = CurrentSlide()
    If cur Is Nothing Then idx = ActivePresentation.Slides.Count + 1 Else idx = cur.SlideIndex + 1
    Set ns = BuildInputSlide(g, idx, rows, opts, "")
    ImgLibLoad ns, imgs
    For Each lk In looks
        cfgTxt = LookFileLoad(CStr(lk), cfgTxt)
    Next lk
    If Len(cfgTxt) > 0 Then ns.Tags.Add TAG_CFG, cfgTxt
    ActiveWindow.View.GotoSlide ns.SlideIndex
    If g = "MANHGHEP" Or g = "LATCAP" Then Say GameTitle(g) & U(": h\u00e3y d\u00e1n l\u1ea1i \u1ea3nh b\u00ed \u1ea9n v\u00e0o slide nh\u1eadp li\u1ec7u tr\u01b0\u1edbc khi t\u1ea1o."), 64
    If AskYesNo(U("\u0110\u00e3 m\u1edf b\u1ed9 n\u1ed9i dung ") & GameTitle(g) & U(" (") & rows.Count & U(" d\u00f2ng). T\u1ea1o tr\u00f2 ch\u01a1i ngay?")) Then GenerateGame
    Exit Sub
badFile:
    Say U("File n\u00e0y kh\u00f4ng ph\u1ea3i b\u1ed9 n\u1ed9i dung c\u1ee7a Tr\u00f2 ch\u01a1i l\u1edbp h\u1ecdc (.tcl) ho\u1eb7c \u0111\u00e3 b\u1ecb h\u1ecfng."), 48
End Sub

' ---------------------------------------------------------------------------
'  NHAP TU EXCEL / CSV
' ---------------------------------------------------------------------------
Public Sub ImportData()
    Dim inS As Slide, ns As Slide, g As String, path As String, ext As String
    Dim grid As Collection, rows As New Collection, cols As Variant, nc As Long
    Dim r As Variant, arr() As String, c As Long, anyText As Boolean, first As Boolean, skipHead As Boolean
    Dim opts As Variant, h As String, firstRow As Variant

    Set inS = NeedInputSlide(U("Nh\u1eadp Excel"))
    If inS Is Nothing Then Exit Sub
    g = inS.Tags(TAG_GAME)
    path = PickFile(U("Ch\u1ecdn file Excel ho\u1eb7c CSV cho tr\u00f2 ") & GameTitle(g), U("Excel ho\u1eb7c CSV"), "*.xlsx;*.xls;*.xlsm;*.csv;*.txt", "")
    If Len(path) = 0 Then Exit Sub
    ext = LCase$(Mid$(path, InStrRev(path, ".") + 1))
    If ext = "csv" Or ext = "txt" Then
        Set grid = ReadCsv(path)
    Else
        Set grid = ReadExcel(path, g)
    End If
    If grid Is Nothing Then Exit Sub

    cols = GameCols(g)
    nc = UBound(cols) + 1
    ' Dong tieu de: tu nhan ra, neu khong chac thi hoi
    skipHead = False
    If grid.Count > 0 Then
        firstRow = grid(1)
        h = Norm(CStr(firstRow(0)))
        If Len(h) > 0 Then
            If h = Norm(CStr(cols(0))) Or InStr(1, Norm(CStr(cols(0))), h, vbTextCompare) = 1 Then
                skipHead = True
            ElseIf grid.Count > 1 Then
                skipHead = AskYesNo(U("D\u00f2ng \u0111\u1ea7u ti\u00ean c\u1ee7a file l\u00e0:") & vbCr & """" & JoinRow(firstRow, nc) & """" & vbCr & vbCr & _
                                    U("\u0110\u00e2y c\u00f3 ph\u1ea3i d\u00f2ng ti\u00eau \u0111\u1ec1 c\u1ed9t (b\u1ecf qua khi nh\u1eadp)?"))
            End If
        End If
    End If
    first = True
    For Each r In grid
        If first And skipHead Then
            first = False
        Else
            first = False
            ReDim arr(0 To nc - 1)
            anyText = False
            For c = 0 To nc - 1
                If c <= UBound(r) Then arr(c) = CleanText(CStr(r(c)))
                If Len(arr(c)) > 0 Then anyText = True
            Next c
            If anyText Then rows.Add arr
        End If
    Next r
    If rows.Count = 0 Then
        Say U("Kh\u00f4ng t\u00ecm th\u1ea5y d\u00f2ng n\u1ed9i dung n\u00e0o trong file."), 48
        Exit Sub
    End If
    If Not AskYesNo(U("T\u00ecm th\u1ea5y ") & rows.Count & U(" d\u00f2ng n\u1ed9i dung cho tr\u00f2 ") & GameTitle(g) & "." & vbCr & _
                    U("Th\u1ee9 t\u1ef1 c\u1ed9t c\u1ea7n kh\u1edbp v\u1edbi b\u1ea3ng nh\u1eadp li\u1ec7u: ") & Join(cols, " | ") & vbCr & vbCr & _
                    U("Thay to\u00e0n b\u1ed9 n\u1ed9i dung trong b\u1ea3ng nh\u1eadp li\u1ec7u b\u1eb1ng d\u1eef li\u1ec7u n\u00e0y?")) Then Exit Sub

    Set ns = ReplaceInputData(inS, rows)
    If AskYesNo(U("\u0110\u00e3 nh\u1eadp ") & rows.Count & U(" d\u00f2ng. T\u1ea1o / c\u1eadp nh\u1eadt tr\u00f2 ch\u01a1i ngay?")) Then GenerateGame
End Sub

' Ban 1.7: thay noi dung bang nhap lieu (giu tuy chon, cau hinh, hinh anh)
Public Function ReplaceInputData(ByVal inS As Slide, ByVal rows As Collection) As Slide
    Dim g As String, opts As Variant, ns As Slide, cfg As String
    g = inS.Tags(TAG_GAME)
    opts = ReadOpts(FindTable(inS, "OPTS").Table)
    cfg = inS.Tags(TAG_CFG)
    Set ns = BuildInputSlide(g, inS.SlideIndex, rows, opts, inS.Tags(TAG_ID))
    If Len(cfg) > 0 Then ns.Tags.Add TAG_CFG, cfg
    If g = "MANHGHEP" Or g = "GANNHAN" Or g = "LATCAP" Then CopyPicture inS, ns
    ImgCarry inS, ns
    inS.Delete
    ActiveWindow.View.GotoSlide ns.SlideIndex
    Set ReplaceInputData = ns
End Function

Private Function JoinRow(ByVal r As Variant, ByVal nc As Long) As String
    Dim c As Long, s As String
    For c = 0 To nc - 1
        If c > UBound(r) Then Exit For
        If c > 0 Then s = s & " | "
        s = s & CStr(r(c))
    Next c
    JoinRow = s
End Function

Private Function ReadExcel(ByVal path As String, ByVal g As String) As Collection
    Dim xl As Object, wb As Object, ws As Object, sh As Object, v As Variant
    Dim out As New Collection, arr() As String, r As Long, c As Long, r0 As Long, c0 As Long, msg As String

    On Error Resume Next
    Set xl = CreateObject("Excel.Application")
    On Error GoTo 0
    If xl Is Nothing Then
        Say U("M\u00e1y ch\u01b0a c\u00e0i Microsoft Excel n\u00ean kh\u00f4ng \u0111\u1ecdc \u0111\u01b0\u1ee3c file .xlsx. H\u00e3y l\u01b0u file th\u00e0nh CSV (File > Save As > CSV UTF-8) r\u1ed3i nh\u1eadp l\u1ea1i."), 48
        Exit Function
    End If
    On Error GoTo fail
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(path, 0, True)
    ' Uu tien trang tinh trung ten tro choi (file mau co moi tro mot trang)
    For Each sh In wb.Worksheets
        If Norm(sh.Name) = Norm(GameTitle(g)) Or UCase$(sh.Name) = g Then
            Set ws = sh
            Exit For
        End If
    Next sh
    If ws Is Nothing Then Set ws = wb.ActiveSheet
    v = ws.UsedRange.Value
    If IsArray(v) Then
        r0 = LBound(v, 1): c0 = LBound(v, 2)
        For r = r0 To UBound(v, 1)
            ReDim arr(0 To UBound(v, 2) - c0)
            For c = c0 To UBound(v, 2)
                If Not IsError(v(r, c)) Then
                    If Not IsEmpty(v(r, c)) Then arr(c - c0) = CStr(v(r, c))
                End If
            Next c
            out.Add arr
        Next r
    ElseIf Not IsEmpty(v) Then
        ReDim arr(0 To 0)
        arr(0) = CStr(v)
        out.Add arr
    End If
    wb.Close False
    xl.Quit
    Set ReadExcel = out
    Exit Function
fail:
    msg = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    xl.Quit
    Say U("Kh\u00f4ng \u0111\u1ecdc \u0111\u01b0\u1ee3c file Excel: ") & msg, 16
End Function

' Doc CSV: tu nhan dau phan cach (tab ; ,), ho tro o co ngoac kep va xuong dong
Private Function ReadCsv(ByVal path As String) As Collection
    Dim txt As String, out As New Collection, sep As String, firstLine As String, p As Long
    Dim i As Long, ch As String, inQ As Boolean, field As String, cur As Collection
    Dim nTab As Long, nSemi As Long, nComma As Long

    txt = ReadTextAuto(path)
    txt = Replace(txt, vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    p = InStr(txt, vbLf)
    If p > 0 Then firstLine = Left$(txt, p - 1) Else firstLine = txt
    nTab = UBound(Split(firstLine, vbTab))
    nSemi = UBound(Split(firstLine, ";"))
    nComma = UBound(Split(firstLine, ","))
    If nTab > 0 And nTab >= nSemi And nTab >= nComma Then
        sep = vbTab
    ElseIf nSemi > nComma Then
        sep = ";"
    Else
        sep = ","
    End If

    Set cur = New Collection
    i = 1
    Do While i <= Len(txt)
        ch = Mid$(txt, i, 1)
        If inQ Then
            If ch = """" Then
                If Mid$(txt, i + 1, 1) = """" Then
                    field = field & """": i = i + 1
                Else
                    inQ = False
                End If
            Else
                field = field & ch
            End If
        Else
            If ch = """" Then
                inQ = True
            ElseIf ch = sep Then
                cur.Add field: field = ""
            ElseIf ch = vbLf Then
                cur.Add field: field = ""
                out.Add CollToArray(cur)
                Set cur = New Collection
            Else
                field = field & ch
            End If
        End If
        i = i + 1
    Loop
    If Len(field) > 0 Or cur.Count > 0 Then
        cur.Add field
        out.Add CollToArray(cur)
    End If
    Set ReadCsv = out
End Function

Private Function CollToArray(ByVal c As Collection) As String()
    Dim arr() As String, i As Long
    ReDim arr(0 To c.Count - 1)
    For i = 1 To c.Count
        arr(i - 1) = c(i)
    Next i
    CollToArray = arr
End Function

' Mo file Excel mau (chep sang thu muc thu vien de giao vien sua thoai mai)
Public Sub OpenSampleWorkbook()
    Dim fso As Object, src As String, dst As String, a As AddIn
    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each a In Application.AddIns
        If InStr(1, a.FullName, "TroChoiLopHoc", vbTextCompare) > 0 Then
            If fso.FileExists(a.Path & "\MauNhapLieu.xlsx") Then src = a.Path & "\MauNhapLieu.xlsx"
        End If
    Next a
    If Len(src) = 0 Then
        src = Environ$("APPDATA") & "\Microsoft\AddIns\TroChoiLopHoc\MauNhapLieu.xlsx"
        If Not fso.FileExists(src) Then
            Say U("Kh\u00f4ng t\u00ecm th\u1ea5y file MauNhapLieu.xlsx trong th\u01b0 m\u1ee5c c\u00e0i add-in. H\u00e3y ch\u1ea1y l\u1ea1i b\u1ed9 c\u00e0i."), 48
            Exit Sub
        End If
    End If
    dst = LibFolder() & "\MauNhapLieu.xlsx"
    If Not fso.FileExists(dst) Then fso.CopyFile src, dst
    CreateObject("Shell.Application").ShellExecute dst
End Sub
