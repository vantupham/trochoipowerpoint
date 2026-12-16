Attribute VB_Name = "modMau"
' ===========================================================================
'  Ban 1.7: noi dung mau theo mon va danh sach lop
'   - MauTheoMon.txt di kem add-in; mau_cua_toi.txt (Documents\TroChoiLopHoc)
'     cho bo mau rieng cua giao vien. Moi bo: [KIEU|Mon], moi dong mot dong bang
'   - Danh sach lop: Documents\TroChoiLopHoc\lop\<ten>.txt, moi dong mot ten
' ===========================================================================
Option Explicit

' Duong dan mot file di kem add-in ("" neu khong thay)
Public Function AddinFile(ByVal nm As String) As String
    Dim a As AddIn, p As String
    On Error Resume Next
    For Each a In Application.AddIns
        If InStr(1, a.FullName, "TroChoiLopHoc", vbTextCompare) > 0 Then
            p = a.Path & "\" & nm
            If Len(Dir$(p)) > 0 Then
                AddinFile = p
                Exit Function
            End If
        End If
    Next a
    p = Environ$("APPDATA") & "\Microsoft\AddIns\TroChoiLopHoc\" & nm
    If Len(Dir$(p)) > 0 Then AddinFile = p
End Function

Public Function SampleMinePath() As String
    SampleMinePath = LibFolder() & "\mau_cua_toi.txt"
End Function

' Kieu bo mau dung duoc cho tro g ("" neu chua co)
Public Function SampleKind(ByVal g As String) As String
    Select Case g
        Case "KEOCO", "TRONGCAY", "HAIQUA", "HOPQUA", "COONTAP", "MANHGHEP", "NHANH": SampleKind = "QA"
        Case "DUNGSAI": SampleKind = "TF"
        Case "LOAITRU", "LEOTHANG", "NEMBONG": SampleKind = "MC"
        Case "PHANLOAI": SampleKind = "GROUP"
        Case "SAPXEP": SampleKind = "ORDER"
        Case "NOICAP", "LATTHE", "LATCAP", "THEGHINHO": SampleKind = "PAIR"
        Case "XEPCHU", "DOANCHU", "TIMTU": SampleKind = "WORD"
    End Select
End Function

Private Function LinesOf(ByVal path As String) As Variant
    Dim t As String
    LinesOf = Split("", vbLf)
    If Len(path) = 0 Then Exit Function
    On Error GoTo done
    If Len(Dir$(path)) = 0 Then Exit Function
    t = ReadTextAuto(path)
    t = Replace(t, vbCrLf, vbLf)
    t = Replace(t, vbCr, vbLf)
    LinesOf = Split(t, vbLf)
done:
End Function

' Duyet ca hai file; voi moi dong cua bo [kind|subj] goi lai bang cach tra ve Collection
'  mode "S": danh sach ten mon; mode "R": cac dong cua mon subj
Private Function Scan(ByVal kind As String, ByVal subj As String, ByVal mode As String) As Collection
    Dim col As Collection, src As Variant, lns As Variant, i As Long, ln As String, cur As String, p As Long
    Dim curKind As String, curSubj As String, seen As String
    Set col = New Collection
    seen = "|"
    For Each src In Array(AddinFile("MauTheoMon.txt"), SampleMinePath())
        lns = LinesOf(CStr(src))
        curKind = "": curSubj = ""
        For i = 0 To UBound(lns)
            ln = CStr(lns(i))
            If Len(ln) > 0 Then
                If AscW(Left$(ln, 1)) = &HFEFF Then ln = Mid$(ln, 2)
            End If
            If Left$(Trim$(ln), 1) = "[" Then
                cur = Trim$(Replace(Replace(Trim$(ln), "[", ""), "]", ""))
                p = InStr(1, cur, "|")
                If p > 0 Then
                    curKind = UCase$(Trim$(Left$(cur, p - 1)))
                    curSubj = Trim$(Mid$(cur, p + 1))
                Else
                    curKind = "": curSubj = ""
                End If
                If mode = "S" And curKind = kind And Len(curSubj) > 0 Then
                    If InStr(1, seen, "|" & curSubj & "|") = 0 Then
                        col.Add curSubj
                        seen = seen & curSubj & "|"
                    End If
                End If
            ElseIf mode = "R" And Left$(ln, 1) <> "#" And Len(Trim$(ln)) > 0 Then
                If curKind = kind And curSubj = subj Then col.Add ln
            End If
        Next i
    Next src
    Set Scan = col
End Function

Public Function SampleSubjects(ByVal g As String) As Collection
    If Len(SampleKind(g)) = 0 Then
        Set SampleSubjects = New Collection
    Else
        Set SampleSubjects = Scan(SampleKind(g), "", "S")
    End If
End Function

' Cac dong mau (mang chuoi du so cot cua tro) cho mon subj
Public Function SampleRows(ByVal g As String, ByVal subj As String) As Collection
    Dim lines As Collection, ln As Variant, p As Variant, nc As Long, arr() As String, c As Long, rows As Collection
    Set rows = New Collection
    Set SampleRows = rows
    If Len(SampleKind(g)) = 0 Then Exit Function
    nc = UBound(GameCols(g)) + 1
    Set lines = Scan(SampleKind(g), subj, "R")
    For Each ln In lines
        p = Split(CStr(ln), vbTab)
        ReDim arr(0 To nc - 1)
        For c = 0 To nc - 1
            If c <= UBound(p) Then arr(c) = Trim$(CStr(p(c)))
        Next c
        rows.Add arr
    Next ln
End Function

' ---------------------------------------------------------------------------
'  Danh sach lop
' ---------------------------------------------------------------------------
Public Function NameGame(ByVal g As String) As Boolean
    Select Case g
        Case "BOCTHAM", "VONGQUAY", "CONGCU", "BANGDIEM", "DUAVEDICH": NameGame = True
    End Select
End Function

Public Function ClassFolder() As String
    Dim fso As Object, p As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    p = LibFolder() & "\lop"
    If Not fso.FolderExists(p) Then fso.CreateFolder p
    ClassFolder = p
End Function

' Ten cac danh sach da luu (ten file, bo .txt)
Public Function ClassNames() As Collection
    Dim fso As Object, f As Object, col As Collection
    Set col = New Collection
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each f In fso.GetFolder(ClassFolder()).Files
        If LCase$(Right$(f.Name, 4)) = ".txt" Then col.Add Left$(f.Name, Len(f.Name) - 4)
    Next f
    Set ClassNames = col
End Function

Public Function ClassLoad(ByVal nm As String) As Collection
    Dim lns As Variant, i As Long, col As Collection, s As String
    Set col = New Collection
    lns = LinesOf(ClassFolder() & "\" & nm & ".txt")
    For i = 0 To UBound(lns)
        s = Trim$(Replace(CStr(lns(i)), vbTab, " "))
        If Len(s) > 0 Then
            If AscW(Left$(s, 1)) = &HFEFF Then s = Mid$(s, 2)
        End If
        If Len(s) > 0 Then col.Add s
    Next i
    Set ClassLoad = col
End Function

Private Function CleanName(ByVal s As String) As String
    Dim b As Variant
    For Each b In Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbTab, vbCr, vbLf)
        s = Replace(s, CStr(b), " ")
    Next b
    s = Trim$(s)
    If Len(s) > 60 Then s = Left$(s, 60)
    CleanName = s
End Function

' Ghi danh sach; tra ve ten file da dung ("" neu loi)
Public Function ClassSave(ByVal nm As String, ByVal names As Collection) As String
    Dim t As String, v As Variant
    On Error GoTo bad
    nm = CleanName(nm)
    If Len(nm) = 0 Then Exit Function
    For Each v In names
        t = t & CStr(v) & vbCrLf
    Next v
    WriteUtf8 ClassFolder() & "\" & nm & ".txt", t
    ClassSave = nm
    Exit Function
bad:
    ClassSave = ""
End Function

' Dong bang nhap lieu tu danh sach ten (cot dau la ten)
Public Function RowsFromNames(ByVal g As String, ByVal names As Collection) As Collection
    Dim rows As Collection, v As Variant, arr() As String, nc As Long
    Set rows = New Collection
    nc = UBound(GameCols(g)) + 1
    For Each v In names
        ReDim arr(0 To nc - 1)
        arr(0) = CStr(v)
        rows.Add arr
    Next v
    Set RowsFromNames = rows
End Function
