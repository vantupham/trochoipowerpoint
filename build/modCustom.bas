Attribute VB_Name = "modCustom"
' ===========================================================================
'  Tuy chinh ca nhan cho giao vien
'   - Cau hinh cua moi tro luu trong tag CLG_CFG cua slide nhap lieu:
'     moi dong "khoa<tab>gia tri" (FONT, SIZE, LANG) hoac "L<tab>nhan goc<tab>nhan moi"
'   - Mac dinh cua toi: Documents\TroChoiLopHoc\caidat.txt, cung dinh dang, them
'     "THEME<tab>ten giao dien" va "O<tab>ma tro<tab>so dong<tab>gia tri"
'   - TX(vi, en): chu hien tren slide tro choi, theo ngon ngu va nhan giao vien sua
' ===========================================================================
Option Explicit

Public Const TAG_CFG As String = "CLG_CFG"

' Ngon ngu cua tro dang tao: "" hoac "VI" = Tieng Viet, "EN" = English
Public gLang As String
' Ban 1.6: am thanh (mac dinh tat): vo tay o slide ket thuc, chuong o slide mo dau
Public gSoundOn As Boolean
' Nhan giao vien sua: khoa = nhan goc tieng Viet
Private mLbl As Collection

' ---------------------------------------------------------------------------
'  Doc, ghi cau hinh dang van ban
' ---------------------------------------------------------------------------
Public Function CfgGet(ByVal cfg As String, ByVal key As String) As String
    Dim lns As Variant, i As Long, p As Variant
    lns = Split(cfg, vbLf)
    For i = 0 To UBound(lns)
        p = Split(CStr(lns(i)), vbTab)
        If UBound(p) >= 1 Then
            If CStr(p(0)) = key Then CfgGet = CStr(p(1)): Exit Function
        End If
    Next i
End Function

' Ghi (hoac xoa neu v rong) mot dong "key<tab>v"
Public Function CfgSet(ByVal cfg As String, ByVal key As String, ByVal v As String) As String
    Dim lns As Variant, i As Long, p As Variant, out As String
    lns = Split(cfg, vbLf)
    For i = 0 To UBound(lns)
        If Len(lns(i)) > 0 Then
            p = Split(CStr(lns(i)), vbTab)
            If CStr(p(0)) <> key Then out = out & lns(i) & vbLf
        End If
    Next i
    If Len(v) > 0 Then out = out & key & vbTab & Replace(Replace(v, vbTab, " "), vbLf, " ") & vbLf
    CfgSet = out
End Function

' Nhan sua: "L<tab>goc<tab>moi"
Public Function CfgLabel(ByVal cfg As String, ByVal orig As String) As String
    Dim lns As Variant, i As Long, p As Variant
    lns = Split(cfg, vbLf)
    For i = 0 To UBound(lns)
        p = Split(CStr(lns(i)), vbTab)
        If UBound(p) >= 2 Then
            If CStr(p(0)) = "L" And CStr(p(1)) = orig Then CfgLabel = CStr(p(2)): Exit Function
        End If
    Next i
End Function

Public Function CfgSetLabel(ByVal cfg As String, ByVal orig As String, ByVal v As String) As String
    Dim lns As Variant, i As Long, p As Variant, out As String
    lns = Split(cfg, vbLf)
    For i = 0 To UBound(lns)
        If Len(lns(i)) > 0 Then
            p = Split(CStr(lns(i)), vbTab)
            If UBound(p) >= 2 Then
                If CStr(p(0)) = "L" And CStr(p(1)) = orig Then GoTo skip
            End If
            out = out & lns(i) & vbLf
        End If
skip:
    Next i
    v = Trim$(Replace(Replace(v, vbTab, " "), vbLf, " "))
    If Len(v) > 0 Then out = out & "L" & vbTab & orig & vbTab & v & vbLf
    CfgSetLabel = out
End Function

' Bo cac dong rieng cua "mac dinh cua toi" (THEME, O) -> phan dung chung cho mot tro
Public Function CfgCommon(ByVal cfg As String) As String
    Dim lns As Variant, i As Long, p As Variant, out As String
    lns = Split(cfg, vbLf)
    For i = 0 To UBound(lns)
        If Len(lns(i)) > 0 Then
            p = Split(CStr(lns(i)), vbTab)
            If CStr(p(0)) <> "THEME" And CStr(p(0)) <> "O" Then out = out & lns(i) & vbLf
        End If
    Next i
    CfgCommon = out
End Function

' Gia tri tuy chon rieng tung tro trong mac dinh: "O<tab>g<tab>i<tab>v"
Public Function CfgOpt(ByVal cfg As String, ByVal g As String, ByVal i As Long) As String
    Dim lns As Variant, k As Long, p As Variant
    lns = Split(cfg, vbLf)
    For k = 0 To UBound(lns)
        p = Split(CStr(lns(k)), vbTab)
        If UBound(p) >= 3 Then
            If CStr(p(0)) = "O" And CStr(p(1)) = g And CStr(p(2)) = CStr(i) Then CfgOpt = CStr(p(3)): Exit Function
        End If
    Next k
End Function

Public Function CfgSetOpt(ByVal cfg As String, ByVal g As String, ByVal i As Long, ByVal v As String) As String
    Dim lns As Variant, k As Long, p As Variant, out As String, same As Boolean
    lns = Split(cfg, vbLf)
    For k = 0 To UBound(lns)
        If Len(lns(k)) > 0 Then
            p = Split(CStr(lns(k)), vbTab)
            same = False
            If UBound(p) >= 3 Then
                same = (CStr(p(0)) = "O" And CStr(p(1)) = g And CStr(p(2)) = CStr(i))
            End If
            If Not same Then out = out & lns(k) & vbLf
        End If
    Next k
    v = Replace(Replace(v, vbTab, " "), vbLf, " ")
    If Len(v) > 0 Then out = out & "O" & vbTab & g & vbTab & i & vbTab & v & vbLf
    CfgSetOpt = out
End Function

' ---------------------------------------------------------------------------
'  Mac dinh cua toi (file caidat.txt)
' ---------------------------------------------------------------------------
Public Function MyDefaultsPath() As String
    MyDefaultsPath = LibFolder() & "\caidat.txt"
End Function

Public Function LoadMyDefaults() As String
    Dim fso As Object, t As String
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(MyDefaultsPath()) Then
        t = ReadTextAuto(MyDefaultsPath())
        t = Replace(t, vbCrLf, vbLf)
        t = Replace(t, vbCr, vbLf)
    End If
    LoadMyDefaults = t
End Function

Public Sub SaveMyDefaults(ByVal cfg As String)
    WriteUtf8 MyDefaultsPath(), cfg
End Sub

' Slide nhap lieu vua tao: chep cau hinh chung tu mac dinh; tro moi tinh thi ap
' ca giao dien va tuy chon rieng da luu
Public Sub CfgInitInput(ByVal s As Slide, ByVal g As String, ByVal fresh As Boolean)
    Dim d As String, tbl As Table, defs As Variant, i As Long, v As String, ch As Variant, k As Long
    d = LoadMyDefaults()
    If Len(d) = 0 Then Exit Sub
    If Len(s.Tags(TAG_CFG)) = 0 And Len(CfgCommon(d)) > 0 Then s.Tags.Add TAG_CFG, CfgCommon(d)
    If Not fresh Then Exit Sub
    On Error Resume Next
    Set tbl = FindTable(s, "OPTS").Table
    If tbl Is Nothing Then Exit Sub
    defs = GameOpts(g)
    For i = 1 To UBound(defs)
        If i = 1 Then v = CfgGet(d, "THEME") Else v = CfgOpt(d, g, i)
        If Len(v) > 0 And i + 2 <= tbl.Rows.Count Then
            If UBound(defs(i)) >= 2 Then
                ch = Split(CStr(defs(i)(2)), "|")
                k = ChoiceIndex(v, ch)
                If k > 0 Then tbl.Cell(i + 2, 2).Shape.TextFrame.TextRange.Text = ChoiceText(ch, k)
            Else
                tbl.Cell(i + 2, 2).Shape.TextFrame.TextRange.Text = v
            End If
        End If
    Next i
End Sub

' ---------------------------------------------------------------------------
'  Ap cau hinh khi sinh tro choi
' ---------------------------------------------------------------------------
Public Function SizeFactor(ByVal v As String) As Single
    Select Case v
        Case "2": SizeFactor = 1.15
        Case "3": SizeFactor = 1.3
        Case Else: SizeFactor = 1
    End Select
End Function

Public Sub CfgBegin(ByVal inS As Slide, ByRef th As ThemeT)
    Dim cfg As String, f As String, lns As Variant, i As Long, p As Variant
    cfg = inS.Tags(TAG_CFG)
    ' Giao dien cua toi (ban 2.1): mau rieng, anh nen, logo, loi khen
    ApplyMyLook cfg, th
    LookBegin cfg
    f = CfgGet(cfg, "FONT")
    If Len(f) > 0 Then th.FontName = f
    gFontBoost = th.Big * SizeFactor(CfgGet(cfg, "SIZE"))
    gLang = CfgGet(cfg, "LANG")
    ' Nhan vat: mac dinh bat, 3 nguoi moi doi, tron da dang
    gCharOn = (CfgGet(cfg, "CHAR") <> "0")
    gCharN = CLng(Val(CfgGet(cfg, "CHARN")))
    If gCharN < 1 Or gCharN > 4 Then gCharN = 3
    gCharMix = (CfgGet(cfg, "CHARMIX") <> "0")
    ' Hieu ung dong: mac dinh vui nhon (2)
    gCharAnim = 2
    If CfgGet(cfg, "CHARANIM") = "1" Then gCharAnim = 1
    If CfgGet(cfg, "CHARANIM") = "0" Then gCharAnim = 0
    gCharNoParts = False
    gCharTeen = (InStr(1, th.Label, U("Trung h\u1ecdc"), vbTextCompare) > 0)
    gSoundOn = (CfgGet(cfg, "SOUND") = "1")
    Set mLbl = New Collection
    lns = Split(cfg, vbLf)
    On Error Resume Next
    For i = 0 To UBound(lns)
        p = Split(CStr(lns(i)), vbTab)
        If UBound(p) >= 2 Then
            If CStr(p(0)) = "L" Then
                mLbl.Add CStr(p(2)), LblKey(CStr(p(1)))
            End If
        End If
    Next i
End Sub

Public Sub CfgEnd()
    gLang = ""
    gCharOn = False
    gCharN = 3
    gCharMix = True
    gCharTeen = False
    gCharAnim = 0
    gCharNoParts = False
    gSoundOn = False
    LookEnd
    Set mLbl = Nothing
    gFontBoost = 1
End Sub

' Khoa cua Collection khong phan biet hoa thuong va chi nhan ASCII on dinh:
' doi chuoi thanh day ma so
Private Function LblKey(ByVal s As String) As String
    Dim i As Long, out As String
    For i = 1 To Len(s)
        out = out & Hex$(AscW(Mid$(s, i, 1)) And &HFFFF&) & "."
    Next i
    LblKey = "k" & out
End Function

' Chu hien tren slide: nhan giao vien sua > ngon ngu > tieng Viet
Public Function TX(ByVal vi As String, ByVal en As String) As String
    Dim s As String, o As String
    s = vi
    If gLang = "EN" And Len(en) > 0 Then s = en
    If Not mLbl Is Nothing Then
        On Error Resume Next
        o = mLbl(LblKey(vi))
        On Error GoTo 0
        If Len(o) > 0 Then s = o
    End If
    TX = s
End Function

' Ten tro bang tieng Anh (tieu de mac dinh khi chon English)
Public Function GameTitleEN(ByVal g As String) As String
    Select Case g
        Case "DUNGSAI": GameTitleEN = "True or False"
        Case "LOAITRU": GameTitleEN = "Elimination Quiz"
        Case "LEOTHANG": GameTitleEN = "Question Ladder"
        Case "BANGO": GameTitleEN = "Points Board"
        Case "HOPQUA": GameTitleEN = "Mystery Gift"
        Case "DOHINH": GameTitleEN = "Picture Quiz"
        Case "NHANH": GameTitleEN = "Beat the Clock"
        Case "OCHU": GameTitleEN = "Crossword"
        Case "MANHGHEP": GameTitleEN = "Mystery Picture"
        Case "XEPCHU": GameTitleEN = "Unscramble"
        Case "DOANCHU": GameTitleEN = "Guess the Letters"
        Case "TIMTU": GameTitleEN = "Word Search"
        Case "DIENTU": GameTitleEN = "Fill in the Blank"
        Case "LATTHE": GameTitleEN = "Memory Cards"
        Case "LATCAP": GameTitleEN = "Pair Hunt"
        Case "CHOTHUAN": GameTitleEN = "Feed the Animal"
        Case "GHEPTRANH": GameTitleEN = "Picture Puzzle"
        Case "NEMBONG": GameTitleEN = "Basket Toss"
        Case "CANBANG": GameTitleEN = "Balance Scale"
        Case "DICHO": GameTitleEN = "Going Shopping"
        Case "TRUCTG": GameTitleEN = "Timeline"
        Case "NOICAP": GameTitleEN = "Matching"
        Case "PHANLOAI": GameTitleEN = "Sorting"
        Case "SAPXEP": GameTitleEN = "Put in Order"
        Case "GHEPBONG": GameTitleEN = "Shadow Match"
        Case "GANNHAN": GameTitleEN = "Label the Picture"
        Case "VONGQUAY": GameTitleEN = "Lucky Wheel"
        Case "BOCTHAM": GameTitleEN = "Name Draw"
        Case "COONTAP": GameTitleEN = "Review Board Game"
        Case "HAIQUA": GameTitleEN = "Pick a Fruit"
        Case "DUAVEDICH": GameTitleEN = "Race to the Finish"
        Case "BANGDIEM": GameTitleEN = "Team Scoreboard"
        Case "KEOCO": GameTitleEN = "Tug of War"
        Case "TRONGCAY": GameTitleEN = "Grow and Climb"
        Case "CONGCU": GameTitleEN = "Classroom Tools"
        Case "HINHGIONG": GameTitleEN = "Find the Same"
        Case "DIEMKHAC": GameTitleEN = "Spot the Difference"
        Case "DEMSO": GameTitleEN = "Count and Choose"
        Case "NGHETIENG": GameTitleEN = "Listen and Guess"
        Case "BIENMAT": GameTitleEN = "What Is Missing?"
        Case "NHANBIET": GameTitleEN = "Find It"
        Case "THOATHIEM": GameTitleEN = "Escape Room"
        Case "KHOBAU": GameTitleEN = "Treasure Hunt"
        Case "MATTHU": GameTitleEN = "Secret Message"
        Case "MECUNG": GameTitleEN = "Knowledge Maze"
        Case "HAITHAT": GameTitleEN = "Two Truths and a Lie"
        Case "THEGHINHO": GameTitleEN = "Flashcards"
        Case Else: GameTitleEN = GameTitle(g)
    End Select
End Function

' Danh sach nhan hay dung, hien trong hop Tuy chinh: (goc tieng Viet, English)
Public Function LabelList() As Variant
    LabelList = Array( _
        Array(U("\u0110\u00c1P \u00c1N"), "ANSWER"), _
        Array(U("\u0110\u00daNG"), "TRUE"), _
        Array(U("SAI"), "FALSE"), _
        Array(U("Ti\u1ebfp \u25ba"), U("Next \u25ba")), _
        Array(U("\u25c4 Tr\u01b0\u1edbc"), U("\u25c4 Back")), _
        Array(U("\u25c4 V\u1ec1 b\u1ea3ng"), U("\u25c4 Back to board")), _
        Array(U("C\u00e2u ti\u1ebfp"), "Next question"), _
        Array(U("K\u1ebft th\u00fac \u25ba"), U("Finish \u25ba")), _
        Array(U("KI\u1ec2M TRA"), "CHECK"), _
        Array(U("L\u00e0m l\u1ea1i"), "Reset"), _
        Array(U("Ch\u01a1i l\u1ea1i"), "Play again"), _
        Array(U("\u25b6 B\u1eaeT \u0110\u1ea6U"), U("\u25b6 START")), _
        Array(U("H\u1ebeT GI\u1edc!"), "TIME'S UP!"), _
        Array(U("\u0110\u00fang r\u1ed3i!"), "Correct!"), _
        Array(U("Ch\u01b0a \u0111\u00fang, th\u1eed l\u1ea1i nh\u00e9!"), "Not quite, try again!"), _
        Array(U("Tuy\u1ec7t v\u1eddi!"), "Excellent!"), _
        Array(U("B\u00e9 gi\u1ecfi l\u1eafm!"), "Well done!"), _
        Array(U("HO\u00c0N TH\u00c0NH!"), "COMPLETE!"))
End Function

' ---------------------------------------------------------------------------
'  Nut Tuy chinh tren Ribbon
' ---------------------------------------------------------------------------
Public Sub CLG_OnCustomize(control As Object)
    Dim inS As Slide, frm As Object, act As String, ov As Variant, cfg As String, rows As Collection, ns As Slide
    On Error GoTo fail
    Set inS = NeedInputSlide(U("T\u00f9y ch\u1ec9nh"))
    If inS Is Nothing Then Exit Sub
    Set frm = VBA.UserForms.Add("CLG_SettingsForm")
    frm.Setup inS
    frm.Show
    act = frm.Action
    If act = "APPLY" Or act = "DATA" Then
        ov = frm.ResultOpts
        cfg = frm.ResultCfg
    End If
    If act = "DATA" Then Set rows = frm.ResultRows
    Unload frm
    If act = "APPLY" Then CustomApply inS, ov, cfg
    If act = "DATA" Then
        ' Ban 1.7: nap mau / danh sach lop: luu thiet lap dang chon roi thay noi dung bang
        CustomStore inS, ov, cfg
        Set ns = ReplaceInputData(inS, rows)
        If AskYesNo(U("\u0110\u00e3 n\u1ea1p ") & rows.Count & U(" d\u00f2ng v\u00e0o b\u1ea3ng nh\u1eadp li\u1ec7u. T\u1ea1o / c\u1eadp nh\u1eadt tr\u00f2 ch\u01a1i ngay?")) Then GenerateGame
    End If
    Exit Sub
fail:
    Say U("Kh\u00f4ng m\u1edf \u0111\u01b0\u1ee3c h\u1ed9p T\u00f9y ch\u1ec9nh: ") & Err.Description & vbCr & vbCr & _
        U("N\u1ebfu add-in \u0111\u01b0\u1ee3c \u0111\u00f3ng g\u00f3i th\u1ee7 c\u00f4ng, h\u00e3y ch\u1ea1y l\u1ea1i DongGoi.bat \u0111\u1ec3 t\u1ea1o h\u1ed9p tho\u1ea1i T\u00f9y ch\u1ec9nh."), 16
End Sub

' Hop Tuy chinh bam Ap dung: ghi tuy chon vao bang, cau hinh vao tag, roi tao lai
Public Sub CustomApply(ByVal inS As Slide, ByVal optVals As Variant, ByVal cfg As String)
    CustomStore inS, optVals, cfg
    ActiveWindow.View.GotoSlide inS.SlideIndex
    GenerateGame
End Sub

' Ghi tuy chon vao bang tuy chon va cau hinh vao tag cua slide nhap lieu
Public Sub CustomStore(ByVal inS As Slide, ByVal optVals As Variant, ByVal cfg As String)
    Dim tbl As Table, i As Long
    Set tbl = FindTable(inS, "OPTS").Table
    For i = 0 To UBound(optVals)
        If i + 2 <= tbl.Rows.Count Then
            If tbl.Cell(i + 2, 2).Shape.TextFrame.TextRange.Text <> CStr(optVals(i)) Then
                tbl.Cell(i + 2, 2).Shape.TextFrame.TextRange.Text = CStr(optVals(i))
            End If
        End If
    Next i
    If Len(cfg) > 0 Then
        inS.Tags.Add TAG_CFG, cfg
    ElseIf Len(inS.Tags(TAG_CFG)) > 0 Then
        inS.Tags.Delete TAG_CFG
    End If
End Sub
