Attribute VB_Name = "M20_SetKutuphanesi"
Option Explicit

' ============================================================
' RECONCILIA v2.0 RC3  -  M20_SetKutuphanesi
' Versioned Transfer Set Library, multi-panel management, and
' bidirectional Studio <-> Excel .rset.json portability (UX-04).
' Zero Python dependency; runs cleanly on standalone Excel VBA.
' ============================================================

Private Const SET_FORMAT As String = "reconcilia-transfer-set-v2"
Private Const SET_SCHEMA_VER As String = "2.0.0"

' Extended metadata columns on Setler (beyond ST_SON=15)
Private Const ST_VERSIYON As Long = 16
Private Const ST_VARSAYILAN As Long = 17
Private Const ST_SON_KULLANIM As Long = 18
Private Const ST_DURUM As Long = 19
Private Const ST_META_SON As Long = 19


Public Sub SetSeridiniKur(ByVal pnl As Worksheet, ByVal xSet As Double, ByVal sag As Double)
    Dim ySet As Double, hSet As Double, wBtn As Double, wSet As Double
    Dim shp As Shape
    Dim aktifAd As String

    ySet = pnl.Rows(2).Top
    hSet = pnl.Rows(2).Height
    wBtn = 69
    wSet = sag - xSet - 3 * (wBtn + SERIT_BUTON_ARALIK)

    aktifAd = AktifSetAdiOku()

    On Error Resume Next
    pnl.Shapes("AP_SET_AKTIF").Delete
    pnl.Shapes("AP_SET_YUKLE").Delete
    pnl.Shapes("AP_SET_KAYDET").Delete
    pnl.Shapes("AP_SET_KUTUP").Delete
    On Error GoTo 0

    Set shp = pnl.Shapes.AddShape(5, xSet, ySet + 1, wSet, hSet - 2)
    shp.Name = "AP_SET_AKTIF"
    shp.Fill.ForeColor.RGB = Palet(prVurguZemin)
    shp.Line.ForeColor.RGB = Palet(prVurgu)
    shp.Line.Weight = 0.75
    shp.OnAction = "SetKutuphanesiAc"
    shp.Placement = xlFreeFloating
    With shp.TextFrame2
        .MarginLeft = 6: .MarginRight = 6: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = 3
        .WordWrap = 0
        .TextRange.Text = AktifSetBicimi(aktifAd)
        .TextRange.Font.Name = PANEL_YAZI_TIPI
        .TextRange.Font.Size = YZ_DIPNOT
        .TextRange.Font.Bold = -1
        .TextRange.Font.Fill.ForeColor.RGB = Palet(prVurgu)
    End With

    xSet = xSet + wSet + SERIT_BUTON_ARALIK
    Set shp = pnl.Shapes.AddShape(5, xSet, ySet + 1, wBtn, hSet - 2)
    shp.Name = "AP_SET_YUKLE"
    shp.Fill.ForeColor.RGB = Palet(prZemin)
    shp.Line.ForeColor.RGB = Palet(prCerceve)
    shp.Line.Weight = 0.75
    shp.OnAction = "SetYukle"
    shp.Placement = xlFreeFloating
    With shp.TextFrame2
        .MarginLeft = 4: .MarginRight = 4: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = 3
        .TextRange.Text = ExcelMetni("Set Y#ukle", "Load set", "Charger")
        .TextRange.Font.Name = PANEL_YAZI_TIPI
        .TextRange.Font.Size = YZ_DIPNOT
        .TextRange.Font.Bold = -1
        .TextRange.Font.Fill.ForeColor.RGB = Palet(prMetin)
        .TextRange.ParagraphFormat.Alignment = 2
    End With

    xSet = xSet + wBtn + SERIT_BUTON_ARALIK
    Set shp = pnl.Shapes.AddShape(5, xSet, ySet + 1, wBtn, hSet - 2)
    shp.Name = "AP_SET_KAYDET"
    shp.Fill.ForeColor.RGB = Palet(prZemin)
    shp.Line.ForeColor.RGB = Palet(prCerceve)
    shp.Line.Weight = 0.75
    shp.OnAction = "SetKaydet"
    shp.Placement = xlFreeFloating
    With shp.TextFrame2
        .MarginLeft = 4: .MarginRight = 4: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = 3
        .TextRange.Text = ExcelMetni("Set Kaydet", "Save set", "Enregistrer")
        .TextRange.Font.Name = PANEL_YAZI_TIPI
        .TextRange.Font.Size = YZ_DIPNOT
        .TextRange.Font.Bold = -1
        .TextRange.Font.Fill.ForeColor.RGB = Palet(prMetin)
        .TextRange.ParagraphFormat.Alignment = 2
    End With

    xSet = xSet + wBtn + SERIT_BUTON_ARALIK
    Set shp = pnl.Shapes.AddShape(5, xSet, ySet + 1, wBtn, hSet - 2)
    shp.Name = "AP_SET_KUTUP"
    shp.Fill.ForeColor.RGB = Palet(prVurgu)
    shp.Line.Visible = 0
    shp.OnAction = "SetKutuphanesiAc"
    shp.Placement = xlFreeFloating
    With shp.TextFrame2
        .MarginLeft = 4: .MarginRight = 4: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = 3
        .TextRange.Text = ExcelMetni("Setler", "Sets", "Ensembles")
        .TextRange.Font.Name = PANEL_YAZI_TIPI
        .TextRange.Font.Size = YZ_DIPNOT
        .TextRange.Font.Bold = -1
        .TextRange.Font.Fill.ForeColor.RGB = Palet(prZemin)
        .TextRange.ParagraphFormat.Alignment = 2
    End With
End Sub


Private Function AktifSetBicimi(ByVal ad As String) As String
    If Trim$(ad) = "" Then
        AktifSetBicimi = ExcelMetni("Set se#cilmedi", "No active set", "Aucun ensemble actif")
    Else
        AktifSetBicimi = ExcelMetni("Set ", "Set ", "Ensemble ") & Sigdir(ad, 24)
    End If
End Function


Public Sub AktifSetBannerGuncelle(ByVal ad As String)
    Dim pnl As Worksheet
    AktifSetAdiYaz ad
    Set pnl = PanelSayfasi()
    If pnl Is Nothing Then Exit Sub
    On Error Resume Next
    pnl.Shapes("AP_SET_AKTIF").TextFrame2.TextRange.Text = AktifSetBicimi(ad)
    On Error GoTo 0
End Sub


Public Function AktifSetAdiOku() As String
    Dim b As Worksheet
    On Error Resume Next
    Set b = ThisWorkbook.Worksheets(SAYFA_BELLEK)
    If Not b Is Nothing Then
        AktifSetAdiOku = Trim$(GuvenliMetin(b.Cells(1, 20).Value))
    End If
    On Error GoTo 0
End Function


Public Sub AktifSetAdiYaz(ByVal ad As String)
    Dim b As Worksheet
    On Error Resume Next
    Set b = ThisWorkbook.Worksheets(SAYFA_BELLEK)
    If Not b Is Nothing Then
        b.Cells(1, 20).Value = HucreMetni(Trim$(ad))
    End If
    On Error GoTo 0
End Sub


Public Sub SetKutuphanesiHazirla()
    Dim st As Worksheet, eskiAktif As Object
    On Error Resume Next
    Set eskiAktif = ActiveSheet
    On Error GoTo 0
    SetSayfasiHazirla
    Set st = ThisWorkbook.Worksheets(SAYFA_SET)
    SayfaAc st
    st.Cells(1, ST_VERSIYON).Value = ExcelMetni("S#UR#UM", "VERSION", "VERSION")
    st.Cells(1, ST_VARSAYILAN).Value = ExcelMetni("VARSAYILAN", "DEFAULT", "PAR D#EFAUT")
    st.Cells(1, ST_SON_KULLANIM).Value = ExcelMetni("SON KULLANIM", "LAST USED", "DERNIER USAGE")
    st.Cells(1, ST_DURUM).Value = ExcelMetni("DURUM", "STATUS", "#ETAT")
    With st.Range(st.Cells(1, 1), st.Cells(1, ST_META_SON))
        .Font.Bold = True
        .Font.Name = PANEL_YAZI_TIPI
        .Font.Color = Palet(prMetin)
        .Interior.Color = Palet(prTabloBaslik)
    End With
    st.Range(st.Columns(ST_VERSIYON), st.Columns(ST_META_SON)).ColumnWidth = 15
    st.Range(st.Cells(1, 1), st.Cells(1, ST_META_SON)).WrapText = True
    st.Rows(1).RowHeight = 30
    st.Tab.Color = Palet(prVurgu)
    On Error Resume Next
    st.Activate
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = 1
    ActiveWindow.SplitColumn = 1
    ActiveWindow.FreezePanes = True
    If Not eskiAktif Is Nothing Then
        If eskiAktif.Visible = xlSheetVisible Then eskiAktif.Activate
    End If
    On Error GoTo 0
    SayfaKilitle st
End Sub


Public Sub SetKutuphanesiAc()
    SetKutuphanesiHazirla
    On Error Resume Next
    ThisWorkbook.Worksheets(SAYFA_SET).Activate
    ActiveWindow.ScrollRow = 1
    On Error GoTo 0
End Sub


Public Sub SetMetaGuncelle(ByVal ad As String, ByVal ver As Long, ByVal varsayilan As Boolean, _
                           ByVal durum As String, ByVal sonKullanim As String)
    Dim st As Worksheet, son As Long, i As Long
    SetSayfasiHazirla
    Set st = ThisWorkbook.Worksheets(SAYFA_SET)
    SayfaAc st
    st.Cells(1, ST_VERSIYON).Value = "VERSIYON"
    st.Cells(1, ST_VARSAYILAN).Value = "VARSAYILAN"
    st.Cells(1, ST_SON_KULLANIM).Value = "SON KULLANIM"
    st.Cells(1, ST_DURUM).Value = "DURUM"
    son = st.Cells(st.Rows.Count, ST_AD).End(xlUp).Row
    For i = 2 To son
        If varsayilan And BH(Trim$(GuvenliMetin(st.Cells(i, ST_AD).Value))) <> BH(ad) Then
            st.Cells(i, ST_VARSAYILAN).Value = "Hayir"
        End If
        If BH(Trim$(GuvenliMetin(st.Cells(i, ST_AD).Value))) = BH(ad) Then
            If ver > 0 Then st.Cells(i, ST_VERSIYON).Value = ver
            st.Cells(i, ST_VARSAYILAN).Value = IIf(varsayilan, "Evet", "Hayir")
            If sonKullanim <> "" Then st.Cells(i, ST_SON_KULLANIM).Value = sonKullanim
            If durum <> "" Then st.Cells(i, ST_DURUM).Value = durum
        End If
    Next i
    SayfaKilitle st
End Sub


Private Function SetMevcutVersiyon(ByVal st As Worksheet, ByVal ad As String) As Long
    Dim son As Long, i As Long, v As Long
    son = st.Cells(st.Rows.Count, ST_AD).End(xlUp).Row
    For i = 2 To son
        If BH(Trim$(GuvenliMetin(st.Cells(i, ST_AD).Value))) = BH(ad) Then
            v = CLng(Val(GuvenliMetin(st.Cells(i, ST_VERSIYON).Value)))
            If v < 1 Then v = 1
            If v > SetMevcutVersiyon Then SetMevcutVersiyon = v
        End If
    Next i
End Function


Public Sub SetKopyala()
    Dim st As Worksheet, srcAd As String, dstAd As String
    Dim son As Long, i As Long, yaz As Long, kopyalanan As Long
    SetSayfasiHazirla
    Set st = ThisWorkbook.Worksheets(SAYFA_SET)
    srcAd = Trim$(InputBox("Kopyalanacak kaynak set adi:", "Set Kopyala", AktifSetAdiOku()))
    If srcAd = "" Then Exit Sub
    dstAd = Trim$(InputBox("Yeni set adi:", "Set Kopyala", srcAd & "_KOPYA"))
    If dstAd = "" Then Exit Sub
    If SetMevcutVersiyon(st, dstAd) > 0 Then
        Bildir BS_ENGEL, "Set Kopyala", "'" & dstAd & "' adinda bir set zaten var (cakisma engellendi)."
        Exit Sub
    End If
    EkranKilitle
    SayfaAc st
    son = st.Cells(st.Rows.Count, ST_AD).End(xlUp).Row
    yaz = son
    For i = 2 To son
        If BH(Trim$(GuvenliMetin(st.Cells(i, ST_AD).Value))) = BH(srcAd) Then
            yaz = yaz + 1
            kopyalanan = kopyalanan + 1
            st.Range(st.Cells(i, 1), st.Cells(i, ST_META_SON)).Copy st.Cells(yaz, 1)
            st.Cells(yaz, ST_AD).Value = HucreMetni(dstAd)
            st.Cells(yaz, ST_VERSIYON).Value = 1
            st.Cells(yaz, ST_VARSAYILAN).Value = "Hayir"
            st.Cells(yaz, ST_DURUM).Value = "Etkin"
        End If
    Next i
    SayfaKilitle st
    EkranAc
    If kopyalanan = 0 Then
        Bildir BS_DIKKAT, "Set Kopyala", "Kaynak set bulunamadi: " & srcAd
    Else
        Bildir BS_OK, "Set Kopyala", "'" & srcAd & "' -> '" & dstAd & "' kopyalandi."
    End If
End Sub


Public Sub SetYenidenAdlandir()
    Dim st As Worksheet, eskiAd As String, yeniAd As String
    Dim son As Long, i As Long, adet As Long
    SetSayfasiHazirla
    Set st = ThisWorkbook.Worksheets(SAYFA_SET)
    eskiAd = Trim$(InputBox("Yeniden adlandirilacak set:", "Set Yeniden Adlandir", AktifSetAdiOku()))
    If eskiAd = "" Then Exit Sub
    yeniAd = Trim$(InputBox("Yeni ad:", "Set Yeniden Adlandir"))
    If yeniAd = "" Or BH(yeniAd) = BH(eskiAd) Then Exit Sub
    If SetMevcutVersiyon(st, yeniAd) > 0 Then
        Bildir BS_ENGEL, "Set Yeniden Adlandir", "'" & yeniAd & "' zaten var."
        Exit Sub
    End If
    SayfaAc st
    son = st.Cells(st.Rows.Count, ST_AD).End(xlUp).Row
    For i = 2 To son
        If BH(Trim$(GuvenliMetin(st.Cells(i, ST_AD).Value))) = BH(eskiAd) Then
            st.Cells(i, ST_AD).Value = HucreMetni(yeniAd)
            adet = adet + 1
        End If
    Next i
    SayfaKilitle st
    If adet > 0 And BH(AktifSetAdiOku()) = BH(eskiAd) Then AktifSetBannerGuncelle yeniAd
    Bildir IIf(adet > 0, BS_OK, BS_DIKKAT), "Set Yeniden Adlandir", IIf(adet > 0, "Guncellendi: " & yeniAd, "Bulunamadi: " & eskiAd)
End Sub


Public Sub SetVarsayilanYap()
    Dim ad As String
    ad = Trim$(InputBox("Varsayilan yapilacak set:", "Varsayilan Set", AktifSetAdiOku()))
    If ad = "" Then Exit Sub
    If SetMevcutVersiyon(ThisWorkbook.Worksheets(SAYFA_SET), ad) = 0 Then
        Bildir BS_DIKKAT, "Varsayilan Set", "Set bulunamadi: " & ad
        Exit Sub
    End If
    SetMetaGuncelle ad, 0, True, "Etkin", ""
    Bildir BS_OK, "Varsayilan Set", "'" & ad & "' varsayilan set yapildi."
End Sub


Public Sub SetArsivle()
    Dim ad As String
    ad = Trim$(InputBox("Arsivlenecek set:", "Set Arsivle"))
    If ad = "" Then Exit Sub
    SetMetaGuncelle ad, 0, False, "Arsiv", ""
    Bildir BS_OK, "Set Arsivle", "'" & ad & "' arsivlendi (silinmedi)."
End Sub


Private Function JsonKac(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    JsonKac = s
End Function


Private Function DosyaAdiYalniz(ByVal rawPath As String) As String
    Dim p As Long, q As Long
    p = InStrRev(rawPath, "\")
    q = InStrRev(rawPath, "/")
    If q > p Then p = q
    If p > 0 Then
        DosyaAdiYalniz = Mid$(rawPath, p + 1)
    Else
        DosyaAdiYalniz = rawPath
    End If
End Function


Public Function SetDisaAktar(Optional ByVal dosyaYolu As String = "", Optional ByVal setAdi As String = "") As String
    Dim st As Worksheet, prf As Worksheet
    Dim ad As String, outPath As String, fn As Long
    Dim son As Long, i As Long, pSay As Long, ver As Long
    Dim pNo As Long, hDosya As String, hSayfa As String, prfAd As String
    Dim tCol As String, hCol As String, iCol As String, yMod As String
    Dim aCol As String, kCol As String, dVal As String, sabStr As String
    Dim panelsJson As String, mapsJson As String, constsJson As String, unsupJson As String
    Dim nowIso As String, fullJson As String

    SetSayfasiHazirla
    ProfilSayfasiHazirla
    Set st = ThisWorkbook.Worksheets(SAYFA_SET)
    Set prf = ThisWorkbook.Worksheets(SAYFA_PROFIL)

    ad = Trim$(setAdi)
    If ad = "" Then ad = AktifSetAdiOku()
    If ad = "" Then ad = Trim$(InputBox("Disa aktarilacak set adi:", "Set Disa Aktar"))
    If ad = "" Then Exit Function

    outPath = Trim$(dosyaYolu)
    If outPath = "" Then
        outPath = Trim$(CStr(Application.GetSaveAsFilename(ad & ".rset.json", "Reconcilia Set (*.rset.json), *.rset.json")))
        If outPath = "" Or BH(outPath) = "FALSE" Then Exit Function
    End If

    ver = SetMevcutVersiyon(st, ad)
    If ver < 1 Then ver = 1
    nowIso = Format$(Now, "yyyy-mm-dd") & "T00:00:00Z"

    son = st.Cells(st.Rows.Count, ST_AD).End(xlUp).Row
    panelsJson = ""
    unsupJson = ""
    For i = 2 To son
        If BH(Trim$(GuvenliMetin(st.Cells(i, ST_AD).Value))) = BH(ad) Then
            pNo = GuvenliSayi(st.Cells(i, ST_PANEL).Value)
            If pNo < 1 Or pNo > 10 Then pNo = 1
            hDosya = DosyaAdiYalniz(GuvenliMetin(st.Cells(i, ST_HEDEF_DOSYA).Value))
            hSayfa = GuvenliMetniAl(st.Cells(i, ST_HEDEF_SAYFA).Value)
            prfAd = GuvenliMetniAl(st.Cells(i, ST_PROFIL).Value)
            tCol = GuvenliMetniAl(st.Cells(i, ST_TUTAR).Value)
            hCol = GuvenliMetniAl(st.Cells(i, ST_HASAR).Value)
            iCol = GuvenliMetniAl(st.Cells(i, ST_IHBAR).Value)
            yMod = StudioYazimModu(GuvenliMetniAl(st.Cells(i, ST_YAZIM).Value), pNo, unsupJson)
            aCol = GuvenliMetniAl(st.Cells(i, ST_ANAHTAR).Value)
            kCol = GuvenliMetniAl(st.Cells(i, ST_KIRILIM).Value)
            dVal = GuvenliMetniAl(st.Cells(i, ST_DONEM).Value)
            sabStr = GuvenliMetniAl(st.Cells(i, ST_SABITLER).Value)

            mapsJson = ProfilEslesmeleriJson(prf, prfAd)
            constsJson = SabitlerJson(sabStr)

            If panelsJson <> "" Then panelsJson = panelsJson & ","
            panelsJson = panelsJson & "{" & _
                """panel_index"":" & pNo & "," & _
                """profile_name"":""" & JsonKac(prfAd) & """," & _
                """write_mode"":""" & yMod & """," & _
                """target_sheet"":" & IIf(hSayfa = "", "null", """" & JsonKac(hSayfa) & """") & "," & _
                """source_sheet"":null," & _
                """optional_paths_metadata"":{""source_filename_hint"":null,""target_filename_hint"":" & IIf(hDosya = "", "null", """" & JsonKac(hDosya) & """") & "}," & _
                """column_mappings"":[" & mapsJson & "]," & _
                """constants"":[" & constsJson & "]," & _
                """filters"":[]," & _
                """control_roles"":{" & RolesJson(tCol, hCol, iCol, aCol, kCol) & "}," & _
                """period_semantics"":{""report_end_hint"":""" & JsonKac(dVal) & """}," & _
                """currency_policy"":{}," & _
                """policy_overrides"":{}" & _
                "}"
            pSay = pSay + 1
        End If
    Next i

    If pSay = 0 Then Exit Function

    fullJson = "{" & _
        """schema_version"":""" & SET_SCHEMA_VER & """," & _
        """format"":""" & SET_FORMAT & """," & _
        """set_id"":""excel-" & JsonKac(BH(ad)) & "-v" & ver & """," & _
        """set_name"":""" & JsonKac(ad) & """," & _
        """version"":" & ver & "," & _
        """description"":""Reconcilia Excel v2.0 RC3 portable set""," & _
        """source_edition"":""excel""," & _
        """is_default"":false," & _
        """archived"":false," & _
        """created_at_utc"":""" & nowIso & """," & _
        """updated_at_utc"":""" & nowIso & """," & _
        """last_used_at_utc"":null," & _
        """unsupported_rules"":[" & unsupJson & "]," & _
        """panels"":[" & panelsJson & "]" & _
        "}"

    fn = FreeFile
    Open outPath For Output As #fn
    Print #fn, fullJson
    Close #fn
    SetDisaAktar = outPath
End Function


Public Function SetIceAktar(Optional ByVal dosyaYolu As String = "", Optional ByVal cakismaModu As String = "") As String
    Dim st As Worksheet, prf As Worksheet, inPath As String, fn As Long, raw As String, lineTxt As String
    Dim ad As String, fmt As String, sVer As String, ver As Long
    Dim mevcutVer As Long, hedefAd As String, modSecim As String
    Dim panelsArr() As String, pCnt As Long, idx As Long, yaz As Long
    Dim pTxt As String, pIdx As Long, profAd As String, wMode As String, tSheet As String, tFile As String
    Dim k As Long

    inPath = Trim$(dosyaYolu)
    If inPath = "" Then
        inPath = Trim$(CStr(Application.GetOpenFilename("Reconcilia Set (*.rset.json), *.rset.json")))
        If inPath = "" Or BH(inPath) = "FALSE" Then Exit Function
    End If

    fn = FreeFile
    Open inPath For Input As #fn
    Do While Not EOF(fn)
        Line Input #fn, lineTxt
        raw = raw & lineTxt & vbLf
    Loop
    Close #fn

    Dim trimmedRaw As String
    trimmedRaw = Trim$(Replace(Replace(raw, vbLf, " "), vbCr, " "))
    fmt = JsonStrOku(raw, "format")
    sVer = JsonStrOku(raw, "schema_version")
    ad = Trim$(JsonStrOku(raw, "set_name"))
    If Left$(trimmedRaw, 1) <> "{" Or Right$(trimmedRaw, 1) <> "}" Or fmt <> SET_FORMAT Or sVer <> SET_SCHEMA_VER Or ad = "" Then
        SetIceAktar = "HATA: Gecersiz veya desteklenmeyen set dosyasi/surumu."
        Exit Function
    End If
    If InStr(1, raw, "password""", vbTextCompare) > 0 Or InStr(1, raw, "token""", vbTextCompare) > 0 Or _
       InStr(1, raw, "secret""", vbTextCompare) > 0 Or InStr(1, raw, "api_key""", vbTextCompare) > 0 Or _
       InStr(1, raw, "authorization""", vbTextCompare) > 0 Or InStr(1, raw, "cookie""", vbTextCompare) > 0 Then
        SetIceAktar = "HATA: Set dosyasinda yasakli gizli anahtar / kimlik bilgisi bulundu."
        Exit Function
    End If

    SetSayfasiHazirla
    ProfilSayfasiHazirla
    Set st = ThisWorkbook.Worksheets(SAYFA_SET)
    Set prf = ThisWorkbook.Worksheets(SAYFA_PROFIL)
    ver = CLng(Val(JsonNumOku(raw, "version")))
    If ver < 1 Then ver = 1

    hedefAd = ad
    mevcutVer = SetMevcutVersiyon(st, hedefAd)
    If mevcutVer > 0 Then
        modSecim = LCase$(Trim$(cakismaModu))
        If modSecim = "" Then modSecim = "error"
        If modSecim = "rename" Then
            hedefAd = ad & "_IMP"
            Do While SetMevcutVersiyon(st, hedefAd) > 0
                hedefAd = hedefAd & "_2"
            Loop
        ElseIf modSecim <> "overwrite" Then
            SetIceAktar = "CAKISMA: '" & ad & "' seti zaten var (sessiz uzerine yazma engellendi)."
            Exit Function
        End If
    End If

    pCnt = JsonPanelleriBol(raw, panelsArr)
    If pCnt = 0 Then
        SetIceAktar = "HATA: Set dosyasinda panel tanimi yok."
        Exit Function
    End If

    SayfaAc st
    If SetMevcutVersiyon(st, hedefAd) > 0 Then SetSatirlariSilPublic st, hedefAd

    yaz = st.Cells(st.Rows.Count, ST_AD).End(xlUp).Row
    For idx = 1 To pCnt
        yaz = yaz + 1
        pTxt = panelsArr(idx)
        pIdx = CLng(Val(JsonNumOku(pTxt, "panel_index")))
        If pIdx < 1 Or pIdx > 10 Then pIdx = idx
        profAd = Trim$(JsonStrOku(pTxt, "profile_name"))
        If profAd = "" Then profAd = hedefAd & "_P" & pIdx
        wMode = JsonStrOku(pTxt, "write_mode")
        tSheet = JsonStrOku(pTxt, "target_sheet")
        tFile = JsonStrOku(pTxt, "target_filename_hint")

        st.Cells(yaz, ST_AD).Value = HucreMetni(hedefAd)
        st.Cells(yaz, ST_PANEL).Value = pIdx
        st.Cells(yaz, ST_HEDEF_DOSYA).Value = HucreMetni(tFile)
        st.Cells(yaz, ST_HEDEF_SAYFA).NumberFormat = "@"
        st.Cells(yaz, ST_HEDEF_SAYFA).Value = tSheet
        st.Cells(yaz, ST_PROFIL).Value = HucreMetni(profAd)
        st.Cells(yaz, ST_YAZIM).Value = ExcelYazimModu(wMode)
        st.Cells(yaz, ST_TUTAR).Value = HucreMetni(JsonIlkListeMetni(pTxt, "amount_cols"))
        st.Cells(yaz, ST_HASAR).Value = HucreMetni(JsonStrOku(pTxt, "loss_date_col"))
        st.Cells(yaz, ST_IHBAR).Value = HucreMetni(JsonStrOku(pTxt, "report_date_col"))
        st.Cells(yaz, ST_ANAHTAR).Value = HucreMetni(JsonIlkListeMetni(pTxt, "key_cols"))
        st.Cells(yaz, ST_KIRILIM).Value = HucreMetni(JsonIlkListeMetni(pTxt, "breakdown_cols"))
        st.Cells(yaz, ST_SABITLER).Value = HucreMetni(JsonSabitleriCoz(pTxt))
        st.Cells(yaz, ST_VERSIYON).Value = IIf(mevcutVer > 0 And modSecim = "overwrite", mevcutVer + 1, ver)
        st.Cells(yaz, ST_VARSAYILAN).Value = "Hayir"
        st.Cells(yaz, ST_DURUM).Value = "Ice Aktarildi"

        PanelEslesmeleriProfilaYaz prf, profAd, pTxt
    Next idx
    SayfaKilitle st

    ' Invalidate stale preflight fingerprints and control results across all blocks (K14/K16)
    KontrolSonuclariSifirla 0, "Set ice aktarildi"
    For k = 1 To MAX_BLOK
        BellekYaz "OKIZ|" & k, ""
        OnayManifestosuSil k
    Next k

    OlayYaz "SET ICE AKTAR", 0, 0, 0, "'" & hedefAd & "' ice aktarildi (" & pCnt & " panel)", ""
    SetIceAktar = "OK:" & hedefAd
End Function


Private Sub PanelEslesmeleriProfilaYaz(ByVal prf As Worksheet, ByVal profAd As String, ByVal pTxt As String)
    Dim mapsArr() As String, mCnt As Long, i As Long, pSon As Long
    Dim chunk As String, sh As String, th As String, tm As String, flt As String
    mCnt = JsonDiziObjeleriBol(pTxt, "column_mappings", mapsArr)
    If mCnt = 0 Then Exit Sub
    SayfaAc prf
    ProfilSatirlariSil prf, profAd
    pSon = prf.Cells(prf.Rows.Count, P_AD).End(xlUp).Row
    For i = 1 To mCnt
        chunk = mapsArr(i)
        sh = JsonStrOku(chunk, "source_header")
        th = JsonStrOku(chunk, "target_header")
        tm = JsonStrOku(chunk, "transfer_mode")
        flt = JsonStrOku(chunk, "filter_expression")
        If sh <> "" Or th <> "" Then
            pSon = pSon + 1
            prf.Cells(pSon, P_AD).Value = HucreMetni(profAd)
            prf.Cells(pSon, P_KAYNAK).Value = HucreMetni(sh)
            prf.Cells(pSon, P_HEDEF).Value = HucreMetni(th)
            prf.Cells(pSon, P_FILTRE).Value = HucreMetni(flt)
            prf.Cells(pSon, P_FORMUL).Value = IIf(InStr(LCase$(tm), "formula") > 0, "FORMUL", "")
            prf.Cells(pSon, P_SIRA).Value = i
            prf.Cells(pSon, P_TIP).Value = JsonStrOku(chunk, "expected_data_type")
            prf.Cells(pSon, P_KAYIT).Value = "SET ICE AKTAR"
        End If
    Next i
    SayfaKilitle prf
End Sub


Private Function GuvenliMetniAl(ByVal v As Variant) As String
    GuvenliMetniAl = Trim$(GuvenliMetin(v))
End Function


Private Function StudioYazimModu(ByVal excelText As String, ByVal pNo As Long, ByRef unsupJson As String) As String
    Dim u As String
    u = BH(excelText)
    If InStr(u, "SUTUN") > 0 Then
        StudioYazimModu = "patch_existing_range"
        If unsupJson <> "" Then unsupJson = unsupJson & ","
        unsupJson = unsupJson & "{""rule_type"":""excel_column_tail_mode"",""detail"":""Per-column tail write mapped explicitly to patch_existing_range review."",""panel_index"":" & pNo & "}"
    ElseIf InStr(u, "GERI") > 0 Then
        StudioYazimModu = "gap_insert"
    Else
        StudioYazimModu = "append_sheet_bottom"
    End If
End Function


Private Function ExcelYazimModu(ByVal studioMode As String) As String
    Select Case LCase$(studioMode)
        Case "patch_existing_range": ExcelYazimModu = YazimMetni(ymSutunSonu)
        Case "gap_insert": ExcelYazimModu = YazimMetni(ymGeriAlinan)
        Case Else: ExcelYazimModu = YazimMetni(ymSayfaSonu)
    End Select
End Function


Private Function ProfilEslesmeleriJson(ByVal prf As Worksheet, ByVal prfAd As String) As String
    Dim son As Long, i As Long, out As String, srcC As String, tgtC As String, fltC As String, isMod As String, tipC As String
    Dim tMode As String, pText As Boolean
    If prf Is Nothing Or prfAd = "" Then Exit Function
    son = prf.Cells(prf.Rows.Count, P_AD).End(xlUp).Row
    For i = 2 To son
        If BH(Trim$(GuvenliMetin(prf.Cells(i, P_AD).Value))) = BH(prfAd) Then
            srcC = Trim$(GuvenliMetin(prf.Cells(i, P_KAYNAK).Value))
            tgtC = Trim$(GuvenliMetin(prf.Cells(i, P_HEDEF).Value))
            fltC = Trim$(GuvenliMetin(prf.Cells(i, P_FILTRE).Value))
            isMod = BH(Trim$(GuvenliMetin(prf.Cells(i, P_FORMUL).Value)))
            tipC = Trim$(GuvenliMetin(prf.Cells(i, P_TIP).Value))
            If srcC <> "" Or tgtC <> "" Then
                tMode = IIf(InStr(isMod, "FORMUL") > 0, "formula", "value")
                pText = (BH(tipC) = "METIN" Or InStr(BH(srcC), "POL") > 0 Or InStr(BH(srcC), "TC") > 0 Or InStr(BH(srcC), "NO") > 0)
                If out <> "" Then out = out & ","
                out = out & "{""source_header"":""" & JsonKac(srcC) & """,""target_header"":""" & JsonKac(tgtC) & """,""expected_data_type"":" & _
                      IIf(tipC = "", "null", """" & JsonKac(tipC) & """") & ",""transfer_mode"":""" & tMode & """,""preserve_text_code"":" & _
                      IIf(pText, "true", "false") & ",""filter_expression"":" & IIf(fltC = "", "null", """" & JsonKac(fltC) & """") & "}"
            End If
        End If
    Next i
    ProfilEslesmeleriJson = out
End Function


Private Function SabitlerJson(ByVal sabStr As String) As String
    Dim lines() As String, cols() As String, i As Long, out As String
    If Trim$(sabStr) = "" Then Exit Function
    lines = Split(sabStr, vbLf)
    For i = 0 To UBound(lines)
        If InStr(lines(i), vbTab) > 0 Then
            cols = Split(lines(i), vbTab)
            If Trim$(cols(0)) <> "" Then
                If out <> "" Then out = out & ","
                out = out & "{""target_header"":""" & JsonKac(Trim$(cols(0))) & """,""value"":""" & JsonKac(cols(1)) & """}"
            End If
        End If
    Next i
    SabitlerJson = out
End Function


Private Function RolesJson(ByVal t As String, ByVal h As String, ByVal ih As String, ByVal a As String, ByVal k As String) As String
    RolesJson = """amount_cols"":" & IIf(t = "", "[]", "[""" & JsonKac(t) & """]") & "," & _
                """loss_date_col"":" & IIf(h = "", "null", """" & JsonKac(h) & """") & "," & _
                """report_date_col"":" & IIf(ih = "", "null", """" & JsonKac(ih) & """") & "," & _
                """key_cols"":" & IIf(a = "", "[]", "[""" & JsonKac(a) & """]") & "," & _
                """breakdown_cols"":" & IIf(k = "", "[]", "[""" & JsonKac(k) & """]")
End Function


Private Function JsonStrOku(ByVal raw As String, ByVal key As String) As String
    Dim pat As String, p As Long, q1 As Long, q2 As Long, ch As String, prev As String
    pat = """" & key & """"
    p = InStr(1, raw, pat, vbBinaryCompare)
    If p = 0 Then Exit Function
    p = InStr(p + Len(pat), raw, ":", vbBinaryCompare)
    If p = 0 Then Exit Function
    p = p + 1
    Do While p <= Len(raw) And (Mid$(raw, p, 1) = " " Or Mid$(raw, p, 1) = vbTab Or Mid$(raw, p, 1) = vbCr Or Mid$(raw, p, 1) = vbLf)
        p = p + 1
    Loop
    If Mid$(raw, p, 4) = "null" Then Exit Function
    If Mid$(raw, p, 1) <> """" Then Exit Function
    q1 = p + 1
    q2 = q1
    Do While q2 <= Len(raw)
        ch = Mid$(raw, q2, 1)
        If ch = """" And prev <> "\" Then Exit Do
        If ch = "\" And prev = "\" Then prev = "" Else prev = ch
        q2 = q2 + 1
    Loop
    JsonStrOku = Replace(Replace(Mid$(raw, q1, q2 - q1), "\""", """"), "\\", "\")
End Function


Private Function JsonNumOku(ByVal raw As String, ByVal key As String) As String
    Dim pat As String, p As Long, pEnd As Long, ch As String
    pat = """" & key & """"
    p = InStr(1, raw, pat, vbBinaryCompare)
    If p = 0 Then Exit Function
    p = InStr(p + Len(pat), raw, ":", vbBinaryCompare)
    If p = 0 Then Exit Function
    p = p + 1
    Do While p <= Len(raw) And (Mid$(raw, p, 1) = " " Or Mid$(raw, p, 1) = vbTab)
        p = p + 1
    Loop
    pEnd = p
    Do While pEnd <= Len(raw)
        ch = Mid$(raw, pEnd, 1)
        If (ch >= "0" And ch <= "9") Or ch = "." Or ch = "-" Then pEnd = pEnd + 1 Else Exit Do
    Loop
    JsonNumOku = Mid$(raw, p, pEnd - p)
End Function


Private Function JsonIlkListeMetni(ByVal raw As String, ByVal key As String) As String
    Dim pat As String, p As Long, b1 As Long, b2 As Long, subTxt As String, q1 As Long, q2 As Long
    pat = """" & key & """"
    p = InStr(1, raw, pat, vbBinaryCompare)
    If p = 0 Then Exit Function
    b1 = InStr(p, raw, "[", vbBinaryCompare)
    b2 = InStr(p, raw, "]", vbBinaryCompare)
    If b1 = 0 Or b2 <= b1 + 1 Then Exit Function
    subTxt = Mid$(raw, b1 + 1, b2 - b1 - 1)
    q1 = InStr(subTxt, """")
    If q1 = 0 Then Exit Function
    q2 = InStr(q1 + 1, subTxt, """")
    If q2 > q1 + 1 Then JsonIlkListeMetni = Mid$(subTxt, q1 + 1, q2 - q1 - 1)
End Function


Private Function JsonSabitleriCoz(ByVal pTxt As String) As String
    Dim arr() As String, cnt As Long, i As Long, th As String, valTxt As String, res As String
    cnt = JsonDiziObjeleriBol(pTxt, "constants", arr)
    For i = 1 To cnt
        th = JsonStrOku(arr(i), "target_header")
        valTxt = JsonStrOku(arr(i), "value")
        If th <> "" Then
            If res <> "" Then res = res & vbLf
            res = res & th & vbTab & valTxt
        End If
    Next i
    JsonSabitleriCoz = res
End Function


Private Function JsonPanelleriBol(ByVal raw As String, ByRef panelsArr() As String) As Long
    JsonPanelleriBol = JsonDiziObjeleriBol(raw, "panels", panelsArr)
End Function


Private Function JsonDiziObjeleriBol(ByVal raw As String, ByVal key As String, ByRef outArr() As String) As Long
    Dim pat As String, p As Long, b1 As Long, i As Long, depthArr As Long, depthObj As Long
    Dim objStart As Long, cnt As Long, inStrMode As Boolean, prev As String, ch As String
    pat = """" & key & """"
    p = InStr(1, raw, pat, vbBinaryCompare)
    If p = 0 Then Exit Function
    b1 = InStr(p, raw, "[", vbBinaryCompare)
    If b1 = 0 Then Exit Function
    ReDim outArr(1 To 64)
    depthArr = 1: depthObj = 0: i = b1 + 1
    Do While i <= Len(raw) And depthArr > 0
        ch = Mid$(raw, i, 1)
        If ch = """" And prev <> "\" Then inStrMode = Not inStrMode
        If Not inStrMode Then
            If ch = "[" Then depthArr = depthArr + 1
            If ch = "]" Then depthArr = depthArr - 1
            If ch = "{" Then
                If depthObj = 0 Then objStart = i
                depthObj = depthObj + 1
            ElseIf ch = "}" Then
                depthObj = depthObj - 1
                If depthObj = 0 And objStart > 0 Then
                    cnt = cnt + 1
                    If cnt > UBound(outArr) Then ReDim Preserve outArr(1 To cnt + 32)
                    outArr(cnt) = Mid$(raw, objStart, i - objStart + 1)
                End If
            End If
        End If
        If ch = "\" And prev = "\" Then prev = "" Else prev = ch
        i = i + 1
    Loop
    JsonDiziObjeleriBol = cnt
End Function


Private Sub SetSatirlariSilPublic(ByVal st As Worksheet, ByVal ad As String)
    Dim son As Long, i As Long, rng As Range
    son = st.Cells(st.Rows.Count, ST_AD).End(xlUp).Row
    For i = 2 To son
        If BH(Trim$(GuvenliMetin(st.Cells(i, ST_AD).Value))) = BH(ad) Then
            If rng Is Nothing Then Set rng = st.Rows(i) Else Set rng = Union(rng, st.Rows(i))
        End If
    Next i
    If Not rng Is Nothing Then rng.Delete
End Sub
