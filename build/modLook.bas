Attribute VB_Name = "modLook"
Option Explicit
' ---------------------------------------------------------------------------
'  Tuy bien dot 3 (ban 2.1): Giao dien cua toi va loi khen rieng
'   Khoa CFG: MYBG, MYPRI, MYACC (#RRGGBB), BGIMG, LOGO (duong dan anh),
'             LOGOPOS (1 tren phai, 2 duoi trai, 3 duoi phai),
'             PRAISE, ENCOUR (cac cau cach nhau bang |)
'   Tep .thm (Documents\TroChoiLopHoc\giaodien): cac dong "khoa<tab>gia tri"
' ---------------------------------------------------------------------------

Public gBgImg As String
Public gLogo As String
Public gLogoPos As Long
Private mPraise As Variant
Private mEnc As Variant

Public Function LookKeys() As Variant
    LookKeys = Array("MYBG", "MYPRI", "MYACC", "BGIMG", "LOGO", "LOGOPOS", "PRAISE", "ENCOUR", "FONT")
End Function

' ---- Mau ------------------------------------------------------------------
Public Function MyColorList() As Variant
    MyColorList = Array( _
        Array(U("Tr\u1eafng"), "#FFFFFF"), Array(U("Kem"), "#FFF8E1"), Array(U("V\u00e0ng nh\u1ea1t"), "#FFF59D"), _
        Array(U("H\u1ed3ng nh\u1ea1t"), "#FCE4EC"), Array(U("Xanh tr\u1eddi nh\u1ea1t"), "#E1F5FE"), Array(U("Xanh l\u00e1 nh\u1ea1t"), "#E8F5E9"), _
        Array(U("X\u00e1m nh\u1ea1t"), "#ECEFF1"), Array(U("\u0110\u1ecf"), "#C62828"), Array(U("Cam"), "#E65100"), _
        Array(U("V\u00e0ng \u0111\u1eadm"), "#F9A825"), Array(U("Xanh l\u00e1"), "#2E7D32"), Array(U("Xanh ng\u1ecdc"), "#00796B"), _
        Array(U("Xanh d\u01b0\u01a1ng"), "#1565C0"), Array(U("Xanh \u0111\u1eadm"), "#1A237E"), Array(U("T\u00edm"), "#6A1B9A"), _
        Array(U("H\u1ed3ng"), "#AD1457"), Array(U("N\u00e2u"), "#5D4037"), Array(U("\u0110en"), "#212121"))
End Function

' Chuoi (ten mau trong danh sach hoac #RRGGBB) -> "#RRGGBB"; "" neu khong hieu
Public Function ColorCode(ByVal s As String) As String
    Dim v As Variant, h As String, i As Long
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function
    For Each v In MyColorList()
        If Plain(CStr(v(0))) = Plain(s) Then ColorCode = CStr(v(1)): Exit Function
    Next v
    h = UCase$(Replace(s, "#", ""))
    If Len(h) <> 6 Then Exit Function
    For i = 1 To 6
        If InStr(1, "0123456789ABCDEF", Mid$(h, i, 1)) = 0 Then Exit Function
    Next i
    ColorCode = "#" & h
End Function

Public Function ColorName(ByVal code As String) As String
    Dim v As Variant
    ColorName = code
    For Each v In MyColorList()
        If CStr(v(1)) = UCase$(code) Then ColorName = CStr(v(0)): Exit Function
    Next v
End Function

Public Function CodeToRGB(ByVal code As String) As Long
    Dim h As String
    h = Replace(code, "#", "")
    CodeToRGB = RGB(CLng("&H" & Mid$(h, 1, 2)), CLng("&H" & Mid$(h, 3, 2)), CLng("&H" & Mid$(h, 5, 2)))
End Function

Private Function Lum(ByVal c As Long) As Double
    Lum = 0.299 * (c Mod 256) + 0.587 * ((c \ 256) Mod 256) + 0.114 * ((c \ 65536) Mod 256)
End Function

' Ap mau rieng vao giao dien (goi tu CfgBegin va o xem truoc)
Public Sub ApplyMyLook(ByVal cfg As String, ByRef th As ThemeT)
    Dim c As String
    c = ColorCode(CfgGet(cfg, "MYBG"))
    If Len(c) > 0 Then
        th.Bg = CodeToRGB(c)
        th.Bg2 = Mix(th.Bg, RGB(0, 0, 0), 0.08)
        ' Nen toi: chu va the doi sang mau hop
        If Lum(th.Bg) < 110 Then
            th.Text = RGB(33, 33, 33)
            th.Card = RGB(255, 255, 255)
        End If
    End If
    c = ColorCode(CfgGet(cfg, "MYPRI"))
    If Len(c) > 0 Then
        th.Primary = CodeToRGB(c)
        th.OnPrimary = IIf(Lum(th.Primary) > 170, RGB(33, 33, 33), RGB(255, 255, 255))
    End If
    c = ColorCode(CfgGet(cfg, "MYACC"))
    If Len(c) > 0 Then th.Accent = CodeToRGB(c)
End Sub

' Doc anh nen, logo, loi khen (goi tu CfgBegin); CfgEnd goi LookEnd
Public Sub LookBegin(ByVal cfg As String)
    gBgImg = FileIfExists(CfgGet(cfg, "BGIMG"))
    gLogo = FileIfExists(CfgGet(cfg, "LOGO"))
    gLogoPos = CLng(Val(CfgGet(cfg, "LOGOPOS")))
    If gLogoPos < 1 Or gLogoPos > 3 Then gLogoPos = 1
    mPraise = ListOf(CfgGet(cfg, "PRAISE"))
    mEnc = ListOf(CfgGet(cfg, "ENCOUR"))
End Sub

Public Sub LookEnd()
    gBgImg = ""
    gLogo = ""
    gLogoPos = 1
    mPraise = Empty
    mEnc = Empty
End Sub

Private Function FileIfExists(ByVal p As String) As String
    If Len(p) = 0 Then Exit Function
    On Error Resume Next
    If Len(Dir$(p)) > 0 Then FileIfExists = p
End Function

Private Function ListOf(ByVal s As String) As Variant
    Dim p As Variant, i As Long, out() As String, n As Long
    ListOf = Empty
    If Len(Trim$(s)) = 0 Then Exit Function
    p = Split(s, "|")
    ReDim out(0 To UBound(p))
    For i = 0 To UBound(p)
        If Len(Trim$(CStr(p(i)))) > 0 Then out(n) = Trim$(CStr(p(i))): n = n + 1
    Next i
    If n = 0 Then Exit Function
    ReDim Preserve out(0 To n - 1)
    ListOf = out
End Function

' Loi khen / dong vien: chon ngau nhien trong danh sach cua giao vien, khong co thi dung cau mac dinh
Public Function PraiseText(ByVal dflt As String) As String
    If IsArray(mPraise) Then
        PraiseText = mPraise(Int(Rnd() * (UBound(mPraise) + 1)))
    Else
        PraiseText = dflt
    End If
End Function

Public Function EncText(ByVal dflt As String) As String
    If IsArray(mEnc) Then
        EncText = mEnc(Int(Rnd() * (UBound(mEnc) + 1)))
    Else
        EncText = dflt
    End If
End Function

' ---- Anh nen, logo -------------------------------------------------------
' Goi trong DecorateSlide: True neu da dat anh nen (khi do bo hinh trang tri)
Public Function ApplyBgImage(ByVal s As Slide) As Boolean
    If Len(gBgImg) = 0 Then Exit Function
    On Error GoTo fail
    s.FollowMasterBackground = msoFalse
    s.Background.Fill.UserPicture gBgImg
    ApplyBgImage = True
    Exit Function
fail:
End Function

' Logo tren moi slide cua tro (sau khi ve xong)
Public Sub AddLogos(ByVal id As String)
    Dim s As Slide, pic As Shape, h As Single, x As Single, y As Single
    If Len(gLogo) = 0 Then Exit Sub
    On Error Resume Next
    For Each s In ActivePresentation.Slides
        If s.Tags(TAG_KIND) = "GAME" And s.Tags(TAG_ID) = id Then
            Set pic = Nothing
            Set pic = s.Shapes.AddPicture(gLogo, msoFalse, msoTrue, 0, 0)
            If Not pic Is Nothing Then
                pic.LockAspectRatio = msoTrue
                h = SH * IIf(gLogoPos = 1, 0.085, 0.09)
                pic.Height = h
                If pic.Width > SW * 0.12 Then pic.Width = SW * 0.12
                Select Case gLogoPos
                    Case 2: x = SW * 0.01: y = SH - pic.Height - SH * 0.012
                    Case 3: x = SW - pic.Width - SW * 0.01: y = SH - pic.Height - SH * 0.012
                    Case Else
                        x = SW - pic.Width - SW * 0.006: y = (SH * 0.115 - pic.Height) / 2
                End Select
                pic.Left = x: pic.Top = y
                pic.Name = "CLG_Logo"
                pic.ZOrder msoBringToFront
            End If
        End If
    Next s
End Sub

' Chon mot file anh; "" neu huy
Public Function PickImage(ByVal title As String) As String
    Dim fd As Object
    On Error GoTo fail
    Set fd = Application.FileDialog(3)
    With fd
        .Title = title
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add U("H\u00ecnh \u1ea3nh"), "*.png;*.jpg;*.jpeg;*.gif;*.bmp"
        If .Show <> -1 Then Exit Function
        PickImage = .SelectedItems(1)
    End With
    Exit Function
fail:
End Function

' Chep anh vao thu muc giao dien cua toi de duong dan khong doi (tra ve duong dan moi)
Public Function KeepImage(ByVal p As String) As String
    Dim fso As Object, dest As String
    KeepImage = p
    On Error GoTo done
    Set fso = CreateObject("Scripting.FileSystemObject")
    dest = ThmFolder() & "\" & fso.GetFileName(p)
    If LCase$(dest) <> LCase$(p) Then fso.CopyFile p, dest, True
    KeepImage = dest
done:
End Function

' ---- Tep giao dien .thm ----------------------------------------------------
Public Function ThmFolder() As String
    Dim fso As Object, p As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    p = LibFolder() & "\giaodien"
    If Not fso.FolderExists(p) Then fso.CreateFolder p
    ThmFolder = p
End Function

Public Function ThmNames() As Collection
    Dim fso As Object, f As Object, col As Collection
    Set col = New Collection
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each f In fso.GetFolder(ThmFolder()).Files
        If LCase$(Right$(f.Name, 4)) = ".thm" Then col.Add Left$(f.Name, Len(f.Name) - 4)
    Next f
    Set ThmNames = col
End Function

' Ghi phan giao dien cua cfg (cac khoa LookKeys, them THEME) thanh tep .thm; tra ve ten ("" neu loi)
Public Function ThmSave(ByVal nm As String, ByVal cfg As String, ByVal baseTheme As String) As String
    Dim t As String, k As Variant, v As String, b As Variant
    On Error GoTo bad
    For Each b In Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbTab, vbCr, vbLf)
        nm = Replace(nm, CStr(b), " ")
    Next b
    nm = Trim$(nm)
    If Len(nm) = 0 Then Exit Function
    t = "THEME" & vbTab & baseTheme & vbCrLf
    For Each k In LookKeys()
        v = CfgGet(cfg, CStr(k))
        If Len(v) > 0 Then t = t & CStr(k) & vbTab & v & vbCrLf
    Next k
    WriteUtf8 ThmFolder() & "\" & nm & ".thm", t
    ThmSave = nm
    Exit Function
bad:
End Function

' Doc tep .thm -> chuoi cfg (cac dong khoa<tab>gia tri)
Public Function ThmLoad(ByVal nm As String) As String
    Dim t As String, p As String
    On Error GoTo bad
    p = ThmFolder() & "\" & nm & ".thm"
    If Len(Dir$(p)) = 0 Then Exit Function
    t = ReadTextAuto(p)
    t = Replace(t, vbCrLf, vbLf)
    t = Replace(t, vbCr, vbLf)
    If Len(t) > 0 Then
        If AscW(Left$(t, 1)) = &HFEFF Then t = Mid$(t, 2)
    End If
    ThmLoad = t
bad:
End Function
