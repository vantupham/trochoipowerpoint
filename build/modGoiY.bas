Attribute VB_Name = "modGoiY"
' ===========================================================================
'  Goi y tuy chinh cho tung tro (ban 1.4)
'   - GoiY.txt: file goi y di kem add-in (thu muc cai add-in)
'   - goiy_cua_toi.txt: y tuong rieng cua giao vien trong Documents\TroChoiLopHoc,
'     cap nhat add-in khong ghi de
'  Moi tro bat dau bang [MA], moi dong: KHOA <Tab> phan 1 <Tab> phan 2 <Tab> phan 3
'  Khoa: MUC, Y (y tuong: ten, mo ta, thiet lap Thu ngay), BAM, MEO, MON, LOP
' ===========================================================================
Option Explicit

Public Function GoiYShippedPath() As String
    Dim a As AddIn, p As String
    On Error Resume Next
    For Each a In Application.AddIns
        If InStr(1, a.FullName, "TroChoiLopHoc", vbTextCompare) > 0 Then
            p = a.Path & "\GoiY.txt"
            If Len(Dir$(p)) > 0 Then
                GoiYShippedPath = p
                Exit Function
            End If
        End If
    Next a
    p = Environ$("APPDATA") & "\Microsoft\AddIns\TroChoiLopHoc\GoiY.txt"
    If Len(Dir$(p)) > 0 Then GoiYShippedPath = p
End Function

Public Function GoiYMinePath() As String
    GoiYMinePath = LibFolder() & "\goiy_cua_toi.txt"
End Function

Private Function ReadLinesOf(ByVal path As String) As Variant
    Dim t As String
    ReadLinesOf = Split("", vbLf)
    If Len(path) = 0 Then Exit Function
    On Error GoTo done
    If Len(Dir$(path)) = 0 Then Exit Function
    t = ReadTextAuto(path)
    t = Replace(t, vbCrLf, vbLf)
    t = Replace(t, vbCr, vbLf)
    ReadLinesOf = Split(t, vbLf)
done:
End Function

Private Function PartOf(ByVal p As Variant, ByVal i As Long) As String
    If i <= UBound(p) Then PartOf = Trim$(CStr(p(i)))
End Function

' Cac dong cua tro g: Collection cac mang (khoa, phan 1, phan 2, phan 3, cua toi)
Public Function GoiYEntries(ByVal g As String) As Collection
    Dim col As Collection
    Set col = New Collection
    AddEntries col, ReadLinesOf(GoiYShippedPath()), g, False
    AddEntries col, ReadLinesOf(GoiYMinePath()), g, True
    Set GoiYEntries = col
End Function

Private Sub AddEntries(ByVal col As Collection, ByVal lns As Variant, ByVal g As String, ByVal mine As Boolean)
    Dim i As Long, ln As String, cur As String, p As Variant
    g = UCase$(g)
    For i = 0 To UBound(lns)
        ln = CStr(lns(i))
        If Len(ln) > 0 Then
            If AscW(Left$(ln, 1)) = &HFEFF Then ln = Mid$(ln, 2)
        End If
        If Left$(Trim$(ln), 1) = "[" Then
            cur = UCase$(Trim$(Replace(Replace(Trim$(ln), "[", ""), "]", "")))
        ElseIf Left$(ln, 1) <> "#" And cur = g And InStr(1, ln, vbTab) > 0 Then
            p = Split(ln, vbTab)
            col.Add Array(UCase$(PartOf(p, 0)), PartOf(p, 1), PartOf(p, 2), PartOf(p, 3), mine)
        End If
    Next i
End Sub

' Noi cac dong cung khoa (MEO, MON, LOP...) thanh mot doan, moi dong mot gach dau
Public Function GoiYJoin(ByVal ents As Collection, ByVal key As String, ByVal bullet As String) As String
    Dim e As Variant, s As String
    For Each e In ents
        If e(0) = key And Len(e(1)) > 0 Then
            If Len(s) > 0 Then s = s & vbCr
            s = s & bullet & e(1)
        End If
    Next e
    GoiYJoin = s
End Function

' Cac y tuong: Collection cac mang (ten, mo ta, thiet lap, cua toi)
Public Function GoiYIdeas(ByVal ents As Collection) As Collection
    Dim e As Variant, col As Collection
    Set col = New Collection
    For Each e In ents
        If e(0) = "Y" And Len(e(1)) > 0 Then col.Add Array(e(1), e(2), e(3), e(4))
    Next e
    Set GoiYIdeas = col
End Function

' Doan goi y ngan cho khung Goi y tren slide nhap lieu ("" neu tro chua co goi y)
Public Function GoiYTip(ByVal g As String, Optional ByVal maxMeo As Long = 3) As String
    Dim ents As Collection, ideas As Collection, s As String, e As Variant, n As Long
    On Error GoTo done
    Set ents = GoiYEntries(g)
    If ents.Count = 0 Then Exit Function
    Set ideas = GoiYIdeas(ents)
    For Each e In ents
        If e(0) = "MEO" And n < maxMeo Then
            s = s & U("\u2022 ") & e(1) & vbCr
            n = n + 1
        End If
    Next e
    If ideas.Count > 0 Then
        e = ideas.Item(1)
        s = s & U("\u00dd t\u01b0\u1edfng: ") & e(0)
        If Len(e(1)) > 0 Then s = s & ". " & e(1)
        s = s & vbCr
    End If
    s = s & U("Xem th\u00eam: T\u00f9y ch\u1ec9nh > \u00dd t\u01b0\u1edfng")
    If ideas.Count > 1 Then s = s & " (" & ideas.Count & U(" \u00fd t\u01b0\u1edfng, c\u00f3 n\u00fat Th\u1eed ngay)")
    GoiYTip = s
done:
End Function

' Ghi mot y tuong vao file cua giao vien
Public Function GoiYSaveMine(ByVal g As String, ByVal nm As String, ByVal desc As String, ByVal settings As String) As Boolean
    Dim path As String, t As String
    On Error GoTo bad
    path = GoiYMinePath()
    If Len(Dir$(path)) > 0 Then t = ReadTextAuto(path)
    If Len(t) = 0 Then
        t = U("# \u00dd t\u01b0\u1edfng t\u00f9y ch\u1ec9nh c\u1ee7a t\u00f4i (add-in Tr\u00f2 ch\u01a1i l\u1edbp h\u1ecdc). C\u00f3 th\u1ec3 s\u1eeda b\u1eb1ng Notepad, c\u00e1c ph\u1ea7n c\u00e1ch nhau b\u1eb1ng ph\u00edm Tab.") & vbCrLf
    End If
    If Right$(t, 1) <> vbLf And Right$(t, 1) <> vbCr Then t = t & vbCrLf
    t = t & "[" & UCase$(g) & "]" & vbCrLf & "Y" & vbTab & OneLine(nm) & vbTab & OneLine(desc) & vbTab & OneLine(settings) & vbCrLf
    WriteUtf8 path, t
    GoiYSaveMine = True
    Exit Function
bad:
    GoiYSaveMine = False
End Function

Private Function OneLine(ByVal s As String) As String
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    OneLine = Trim$(Replace(s, vbTab, " "))
End Function

' Gia tri cua mot khoa trong chuoi thiet lap "K=V|K=V"; found = False neu khong co
Public Function GoiYSetting(ByVal settings As String, ByVal key As String, ByRef found As Boolean) As String
    Dim p As Variant, i As Long, k As Long, kk As String
    found = False
    If Len(settings) = 0 Then Exit Function
    p = Split(settings, "|")
    For i = 0 To UBound(p)
        k = InStr(1, CStr(p(i)), "=")
        If k > 1 Then
            kk = UCase$(Trim$(Left$(CStr(p(i)), k - 1)))
            If kk = UCase$(key) Then
                GoiYSetting = Trim$(Mid$(CStr(p(i)), k + 1))
                found = True
                Exit Function
            End If
        End If
    Next i
End Function
