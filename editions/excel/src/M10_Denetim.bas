Attribute VB_Name = "M10_Denetim"
Option Explicit

' ============================================================
' AKTARIM PANELI  v1.0  -  M10_Denetim
'
' AKTUERYAL KONTROL NOKTALARI (K1..K14) ve YONETICI GORUNUMU
'
'   K1 DOSYA, BASLIK & HEDEF   dosya/sayfa erisimi, salt okunur kilit, baslik
'                              yeri/adi, iki kaynak ayni hedefe, hedef aralik
'   K2 MUKERRER AKTARIM        ayni kaynak bu ana dosyada zaten etkin mi
'   K3 SON SATIR & KUYRUK      cogunluk satiri, alt bolum (toplam) ayraci
'   K4 ZORUNLU (YESIL) SUTUN   eslesmeyen yesil sutun + yesil sutunda bos hucre
'   K5 VERI TIPI & SABIT DEGER kaynak/hedef tip catismasi, sabit deger tipi
'   K6 BICIM & KOD KORUMASI    bastaki sifir, 16+ hane, "=..." metin, ##### tasma
'   K7 TUTAR & MUTABAKAT       bozuk/bos/eksi tutar + 4'lu mutabakat (FARK 0,00)
'   K8 HASAR & IHBAR TARIHI    ihbar < hasar, bos / bozuk / metin tarih
'   K9 ANAHTAR TEKILLIGI       anahtar(+tutar+tarih) tekrari, birebir kopya, ana dosya ornegi
'   K10 DONEM TUTARLILIGI      donem sonundan sonra, makul aralik disi tarih
'   K11 MAKULLUK               z-skor (12 ay), buyuk hasar, Benford ilk hane
'   K12 SEMA & KOD KAYMASI     profil/son aktarim semasi, yeni/kaybolan kirilim kodu
'   K13 KATMANLI MUTABAKAT     kirilim x (adet, tutar sutunlari): kaynak = yazilan
'   K14 KAYNAK BUTUNLUGU & SOY On Kontrol -> Aktar kaynak izi, kaydedilmemis kaynak
'
' Durumlar (M01_Ayarlar.KD_*): "-" bekliyor, YOK uygulanmaz, OK, DIKKAT, ENGEL.
'
'   KarneCiz / KarneYaz / KarneHafif : Panel'deki canli KONTROL NOKTALARI
'                                      karnesi (her blokta c+5, satir 8-17)
'   HazirlikGuncelle / HazirlikGoster: seritteki HAZIRLIK gostergesi
'   DenetimOzeti                     : "Denetim" sayfasi (yonetici ozeti)
' ============================================================

Private Const LST_KARNE As Long = 344          ' Listeler<k>: 1..K_SAYI durum, +1 not, +2 kalite


' ============================================================
'  KONTROL NOKTASI ADLARI
' ============================================================

' Hucre/sekil icin Turkce ad
Public Function KontrolAdi(ByVal n As Long) As String
    Select Case n
        Case 1: KontrolAdi = ExcelMetni("Dosya, ba#sl#ik & hedef", "Workbooks and target", "Classeurs et cible")
        Case 2: KontrolAdi = ExcelMetni("M#ukerrer aktar#im", "Duplicate transfer", "Transfert en double")
        Case 3: KontrolAdi = ExcelMetni("Son sat#ir & kuyruk", "End of source data", "Fin des donn#ees source")
        Case 4: KontrolAdi = ExcelMetni("Zorunlu (ye#sil) s#utun", "Required columns", "Colonnes obligatoires")
        Case 5: KontrolAdi = ExcelMetni("Veri tipi & sabit de#ger", "Types and fixed values", "Types et valeurs fixes")
        Case 6: KontrolAdi = ExcelMetni("Bi#cim & kod korumas#i", "Formats and identifiers", "Formats et identifiants")
        Case 7: KontrolAdi = ExcelMetni("Tutar & mutabakat", "Amount reconciliation", "Rapprochement des montants")
        Case 8: KontrolAdi = ExcelMetni("Hasar / ihbar tarihi", "Claim / report dates", "Dates de sinistre et de d#eclaration")
        Case 9: KontrolAdi = ExcelMetni("Anahtar tekilli#gi", "Unique keys", "Unicit#e des cl#es")
        Case 10: KontrolAdi = ExcelMetni("D#onem tutarl#il#i#g#i", "Period consistency", "Coh#erence de la p#eriode")
        Case 11: KontrolAdi = ExcelMetni("Makull#uk & ayk#ir#i de#ger", "Plausibility and outliers", "Plausibilit#e et valeurs atypiques")
        Case 12: KontrolAdi = ExcelMetni("#Sema & kod kaymas#i", "Schema and code drift", "Variations de sch#ema et de codes")
        Case 13: KontrolAdi = ExcelMetni("Katmanl#i mutabakat", "Segment reconciliation", "Rapprochement par segment")
        Case 14: KontrolAdi = ExcelMetni("Kaynak b#ut#unl#u#g#u & soy", "Source integrity and lineage", "Int#egrit#e et tra#cabilit#e source")
    End Select
End Function


' MsgBox / Rapor icin ASCII ad
Public Function KontrolAdiAscii(ByVal n As Long) As String
    Select Case n
        Case 1: KontrolAdiAscii = "DOSYA, BASLIK & HEDEF"
        Case 2: KontrolAdiAscii = "MUKERRER AKTARIM"
        Case 3: KontrolAdiAscii = "SON SATIR & KUYRUK"
        Case 4: KontrolAdiAscii = "ZORUNLU (YESIL) SUTUN"
        Case 5: KontrolAdiAscii = "VERI TIPI & SABIT DEGER"
        Case 6: KontrolAdiAscii = "BICIM & KOD KORUMASI"
        Case 7: KontrolAdiAscii = "TUTAR & MUTABAKAT"
        Case 8: KontrolAdiAscii = "HASAR & IHBAR TARIHI"
        Case 9: KontrolAdiAscii = "ANAHTAR TEKILLIGI"
        Case 10: KontrolAdiAscii = "DONEM TUTARLILIGI"
        Case 11: KontrolAdiAscii = "MAKULLUK & AYKIRI DEGER"
        Case 12: KontrolAdiAscii = "SEMA & KOD KAYMASI"
        Case 13: KontrolAdiAscii = "KATMANLI MUTABAKAT"
        Case 14: KontrolAdiAscii = "KAYNAK BUTUNLUGU & SOY"
    End Select
End Function


' Durumlarin tek satirlik ozeti (dialog icin):
'   "K1 OK  K2 OK  K3 DIKKAT  K4 OK  K5 DIKKAT  K6 OK  K7 OK  K8 -"
Public Function KarneSatiri(durum() As String) As String
    Dim n As Long
    Dim s As String
    For n = 1 To K_SAYI
        s = s & "K" & n & " " & durum(n) & IIf(n < K_SAYI, "  ", "")
        If n = 5 Or n = 10 Then s = s & vbNewLine
    Next n
    KarneSatiri = s
End Function


Public Function KSira(ByVal d As String) As Long
    Select Case d
        Case KD_YOK:    KSira = 1
        Case KD_OK:     KSira = 2
        Case KD_DIKKAT: KSira = 3
        Case KD_ENGEL:  KSira = 4
        Case Else:      KSira = 0
    End Select
End Function


' ============================================================
'  PANEL KARNESI
' ============================================================

Public Sub KarneCiz(ByVal pnl As Worksheet, ByVal k As Long)

    Dim c As Long, n As Long
    Dim durum() As String

    c = BlokSutun(k) + OFS_KARNE
    With pnl.Cells(KARNE_BASLIK, c)
        .Value = ExcelMetni("KONTROL NOKTALARI", "CONTROL CHECKS", "POINTS DE CONTR#OLE")
        .Font.Bold = True
        .Font.Color = Palet(prZemin)
        .Interior.Color = Palet(prBlokBaslik)
        .IndentLevel = 1
        .VerticalAlignment = xlCenter
    End With
    On Error Resume Next
    pnl.Cells(KARNE_BASLIK, c).ClearComments
    pnl.Cells(KARNE_BASLIK, c).AddComment TR("H#izl#i #ozet. Faz, durum ve kan#it i#cin Kontroller'i a#c#in (K01#-K30).")
    pnl.Cells(KARNE_BASLIK, c).Comment.Visible = False
    pnl.Cells(KARNE_BASLIK, c).Comment.Shape.TextFrame.AutoSize = True
    On Error GoTo 0

    ReDim durum(1 To K_SAYI)
    For n = 1 To K_SAYI
        durum(n) = KD_BEKLIYOR
    Next n
    KarneHucreleri pnl, k, durum, TR("YEN#ILE ve #On Kontrol ile dolar"), -1

End Sub


' Karneyi yazar, Listeler'e saklar ve HAZIRLIK gostergesini tazeler
Public Sub KarneYaz(ByVal pnl As Worksheet, ByVal k As Long, durum() As String, ByVal notMetni As String, _
                    Optional ByVal kalite As Double = -1)

    Dim lst As Worksheet
    Dim n As Long

    EkranKilitle
    SayfaAc pnl
    Set lst = ListeSayfasi(k)
    For n = 1 To K_SAYI
        lst.Cells(n, LST_KARNE).Value = durum(n)
    Next n
    lst.Cells(K_SAYI + 1, LST_KARNE).Value = HucreMetni(notMetni)
    lst.Cells(K_SAYI + 2, LST_KARNE).Value = kalite
    KarneHucreleri pnl, k, durum, notMetni, kalite
    HazirlikGuncelle pnl
    SayfaKilitle pnl
    EkranAc

End Sub


Public Sub KarneGorunumunuYenile(ByVal pnl As Worksheet, ByVal k As Long)
    Dim durum() As String, notMetni As String
    If Not SayfaVarMi(SAYFA_LISTE_ONEK & k) Then
        KarneCiz pnl, k
        Exit Sub
    End If
    notMetni = KarneOku(k, durum)
    KarneHucreleri pnl, k, durum, notMetni, KarneKalite(k)
End Sub


Private Sub KarneHucreleri(ByVal pnl As Worksheet, ByVal k As Long, durum() As String, ByVal notMetni As String, _
                           ByVal kalite As Double)

    Dim c As Long, n As Long
    Dim isaret As String
    Dim zemin As Long, yazi As Long
    Dim dahil As Boolean

    c = BlokSutun(k) + OFS_KARNE
    dahil = DahilMi(pnl, k)
    For n = 1 To K_SAYI
        Select Case durum(n)
            Case KD_OK:     isaret = ChrW(10003): zemin = Palet(prZemin):       yazi = Palet(prOk)
            Case KD_DIKKAT: isaret = "!":         zemin = Palet(prDikkatZemin): yazi = Palet(prDikkat)
            Case KD_ENGEL:  isaret = ChrW(10005): zemin = Palet(prEngelZemin):  yazi = Palet(prEngel)
            Case KD_YOK:    isaret = ChrW(8211):  zemin = Palet(prZemin):       yazi = Palet(prPasifMetin)
            Case Else:      isaret = ChrW(9675):  zemin = Palet(prZemin):       yazi = Palet(prIkincilMetin)
        End Select
        If Not dahil Then
            zemin = Palet(prZemin)
            yazi = Palet(prPasifMetin)
        End If
        With pnl.Cells(KARNE_ILK + n - 1, c)
            .Value = isaret & "  K" & n & "  " & KontrolAdi(n)
            .Interior.Color = zemin
            .Font.Color = yazi
            .Font.Bold = (dahil And (durum(n) = KD_DIKKAT Or durum(n) = KD_ENGEL))
            .Font.Size = YZ_GOVDE
            .IndentLevel = 1
            .ShrinkToFit = True
            .HorizontalAlignment = xlLeft
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).Weight = xlHairline
            .Borders(xlEdgeBottom).Color = Palet(prCizgi)
        End With
    Next n

    With pnl.Cells(KARNE_BASLIK, c)
        .Value = ExcelMetni("KONTROL NOKTALARI", "CONTROL CHECKS", "POINTS DE CONTR#OLE")
        .Interior.Color = Palet(prTabloBaslik)
        .Font.Color = Palet(prMetin)
        .Font.Bold = True
        .Font.Size = YZ_GOVDE
        .ShrinkToFit = True
    End With

    ' --- Veri kalitesi skoru (DN-06) ---
    With pnl.Cells(KARNE_KALITE, c)
        .IndentLevel = 1
        .Font.Size = YZ_GOVDE
        .Font.Bold = True
        .Interior.Color = Palet(prZemin)
        If kalite < 0 Or Not dahil Then
            .Value = ExcelMetni("Veri kalitesi bekliyor", "Data quality pending", "Qualit#e des donn#ees en attente")
            .Font.Color = Palet(prPasifMetin)
            .Font.Bold = False
        Else
            .Value = ExcelMetni("Veri kalitesi ", "Data quality ", "Qualit#e ") & Format$(kalite, "0") & " / 100" & _
                     IIf(kalite >= Esik(ekKaliteHedef), "   " & ChrW(10003), _
                         ExcelMetni("  hedef ", "  threshold ", "  seuil ") & Format$(Esik(ekKaliteHedef), "0"))
            .Font.Color = IIf(kalite >= Esik(ekKaliteHedef), Palet(prOk), Palet(prDikkat))
        End If
        .ShrinkToFit = True
    End With

    With pnl.Cells(KARNE_NOT, c)
        .Value = HucreMetni(notMetni)
        .WrapText = True
        .Font.Italic = True
        .Font.Size = YZ_DIPNOT
        .Font.Color = Palet(prIkincilMetin)
        .IndentLevel = 1
    End With
    pnl.Cells(KARNE_NOT + 1, c).Clear
End Sub


' Listeler'de saklanan son karne (Listeler bossa hepsi "-")
Public Function KarneKalite(ByVal k As Long) As Double
    Dim x As Variant
    x = ListeSayfasi(k).Cells(K_SAYI + 2, LST_KARNE).Value
    KarneKalite = -1
    If IsNumeric(x) And Not IsEmpty(x) Then KarneKalite = CDbl(x)
End Function


Public Function KarneOku(ByVal k As Long, durum() As String) As String

    Dim lst As Worksheet
    Dim n As Long

    Set lst = ListeSayfasi(k)
    ReDim durum(1 To K_SAYI)
    For n = 1 To K_SAYI
        durum(n) = Trim$(GuvenliMetin(lst.Cells(n, LST_KARNE).Value))
        If durum(n) = "" Then durum(n) = KD_BEKLIYOR
    Next n
    KarneOku = GuvenliMetin(lst.Cells(K_SAYI + 1, LST_KARNE).Value)

End Function


' YENILE ve eslestirme degisikliklerinde: aninda bilinen K1, K4, K5
' hesaplanir; aktarim verisi gerektirenler (K2, K3, K6, K7, K8) "-"
' (On Kontrol bekliyor) olur. Eski On Kontrol sonucu eslestirme degistigi
' icin artik gecerli degildir.
Public Sub KarneHafif(ByVal pnl As Worksheet, ByVal k As Long)

    Dim lst As Worksheet
    Dim durum() As String
    Dim c As Long, i As Long, son As Long, kaynakSay As Long, eslesen As Long, oneri As Long, n As Long

    Set lst = ListeSayfasi(k)
    c = BlokSutun(k)
    son = BlokSonSatir(pnl, k)
    For i = ILK_SATIR To son
        If Trim$(GuvenliMetin(pnl.Cells(i, c + OFS_KAYNAK).Value)) <> "" Then
            kaynakSay = kaynakSay + 1
            If Trim$(GuvenliMetin(pnl.Cells(i, c + OFS_HEDEF).Value)) <> "" Then
                eslesen = eslesen + 1
                If OneriMi(pnl.Cells(i, c + OFS_HEDEF)) Then oneri = oneri + 1
            End If
        End If
    Next i

    ReDim durum(1 To K_SAYI)
    For n = 1 To K_SAYI
        durum(n) = KD_BEKLIYOR
    Next n

    If kaynakSay = 0 Or Trim$(GuvenliMetin(lst.Cells(1, LST_HEDEF_SUTUNLAR).Value)) = "" Or eslesen = 0 Then
        durum(1) = KD_ENGEL
    ElseIf oneri > 0 Then
        durum(1) = KD_DIKKAT
    Else
        durum(1) = KD_OK
    End If

    If Trim$(GuvenliMetin(lst.Cells(1, LST_HEDEF_SUTUNLAR).Value)) <> "" And kaynakSay > 0 Then
        durum(4) = IIf(Val(GuvenliMetin(lst.Cells(LST_DURUM_YESIL_BOS, LST_DURUM).Value)) > 0, KD_DIKKAT, KD_OK)
        durum(5) = IIf(Val(GuvenliMetin(lst.Cells(LST_DURUM_TIP_UYUSMAZ, LST_DURUM).Value)) > 0, KD_DIKKAT, KD_OK)
    End If
    If AyarMetni(pnl, k, SATIR_TUTAR) = "" Then durum(7) = KD_YOK
    If AyarMetni(pnl, k, SATIR_HASAR) = "" And AyarMetni(pnl, k, SATIR_IHBAR) = "" Then
        durum(8) = KD_YOK
        durum(10) = KD_YOK
    End If
    If AyarMetni(pnl, k, SATIR_ANAHTAR) = "" Then durum(9) = KD_YOK
    If AyarMetni(pnl, k, SATIR_KIRILIM) = "" Then durum(13) = KD_YOK

    KarneYaz pnl, k, durum, TR("Canl#i: K1 K4 K5  #*  tam kontrol: 3 #On Kontrol  (") & Format$(Now, "hh:nn") & ")"

End Sub


' ============================================================
'  HAZIRLIK (serit gostergesi)
'
'  Aktarima dahil (Evet) her panel icin karneye bakar:
'    ENGEL varsa          -> engelli
'    K2/K3/K6/K7/K8 "-"   -> On Kontrol yapilmamis
'    DIKKAT varsa         -> dikkatli hazir
'    hepsi OK / YOK       -> hazir
' ============================================================
Public Sub HazirlikGuncelle(ByVal pnl As Worksheet)

    Dim shp As Object
    Dim k As Long, dahil As Long, hazir As Long, dikkat As Long, engel As Long, bekleyen As Long
    Dim metin As String, renk As Long

    On Error Resume Next
    Set shp = pnl.Shapes(HAZIRLIK_ADI)
    On Error GoTo 0
    If shp Is Nothing Then Exit Sub
    If Not PanelDuzeniGuncel() Then Exit Sub

    For k = 1 To BlokSayisi(pnl)
        If Not BlokGizliMi(pnl, k) And DahilMi(pnl, k) Then
            dahil = dahil + 1
            Select Case OnKontrolHazirlik(k)
                Case KD_ENGEL:    engel = engel + 1
                Case KD_BEKLIYOR: bekleyen = bekleyen + 1
                Case KD_DIKKAT:   dikkat = dikkat + 1
                Case Else:        hazir = hazir + 1
            End Select
        End If
    Next k

    ' BT-07: tek satir, durum zemini + ayni anlamda koyu metin
    If ThisWorkbook.ReadOnly Then
        metin = ExcelMetni("Panel salt okunur", "Panel is read-only", "Panneau en lecture seule")
        engel = engel + 1
    ElseIf dahil = 0 Then
        metin = ExcelMetni("Aktar#im i#cin bir panel se#cin", "Select a panel for transfer", "S#electionnez un panneau #a transf#erer")
    Else
        metin = ExcelMetni("#On kontrol ", "Preflight ", "Pr#econtr#ole ") & (hazir + dikkat) & " / " & dahil
        If engel > 0 Then
            metin = metin & TR("  #*  ") & engel & ExcelMetni(" engel", " blocked", " bloqu#e(s)")
        ElseIf bekleyen > 0 Then
            metin = metin & TR("  #*  ") & bekleyen & ExcelMetni(" bekliyor", " pending", " en attente")
        ElseIf dikkat > 0 Then
            metin = metin & TR("  #*  ") & dikkat & ExcelMetni(" uyar#i", " with warnings", " avec alertes")
        Else
            metin = metin & TR("  #*  ") & ExcelMetni("Sonu#clar#i inceleyin", "Review results", "Examinez les r#esultats")
        End If
    End If

    On Error Resume Next
    AdimlariGuncelle pnl, (engel > 0 Or dahil = 0), (bekleyen > 0)
    shp.TextFrame2.TextRange.Text = metin
    If engel > 0 Then
        shp.Fill.ForeColor.RGB = Palet(prEngelZemin)
        shp.Line.ForeColor.RGB = Palet(prEngel)
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = Palet(prEngel)
    ElseIf bekleyen > 0 Or dikkat > 0 Then
        shp.Fill.ForeColor.RGB = Palet(prDikkatZemin)
        shp.Line.ForeColor.RGB = Palet(prDikkat)
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = Palet(prDikkat)
    ElseIf dahil > 0 Then
        shp.Fill.ForeColor.RGB = Palet(prOkZemin)
        shp.Line.ForeColor.RGB = Palet(prOk)
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = Palet(prOk)
    Else
        shp.Fill.ForeColor.RGB = Palet(prYuzey)
        shp.Line.ForeColor.RGB = Palet(prCizgi)
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = Palet(prIkincilMetin)
    End If
    On Error GoTo 0

End Sub


' K16 is recorded after the full preflight and manifest, including blockers
' beyond the quick mapping card. A commit result is a receipt, not a new approval.
Private Function OnKontrolHazirlik(ByVal k As Long) As String
    Dim run As String, manifest As String, runParts() As String, parts() As String
    Dim durum As String, faz As String, bulgu As Long, kanit As String, tx As String, sonucRun As String, zaman As String
    Dim onayZamani As Date, dakika As Long

    OnKontrolHazirlik = KD_BEKLIYOR
    If BellekOku("KSTALE|" & k) <> "" Then Exit Function
    run = BellekOku("KRUN|" & k)
    If run = "" Then
        If HazirlikDurumu(k) = KD_ENGEL Then OnKontrolHazirlik = KD_ENGEL
        Exit Function
    End If
    runParts = Split(run, vbTab)
    If Not KontrolSonucOku(k, "K16", durum, faz, bulgu, kanit, tx, sonucRun, zaman) Then Exit Function
    If sonucRun <> runParts(0) Then Exit Function
    If durum = "BLOCK" Or durum = "ERROR" Then
        OnKontrolHazirlik = KD_ENGEL
        Exit Function
    End If
    If durum <> "PASS" Or faz <> "PREFLIGHT" Then Exit Function
    If KontrolSonucOku(k, "K29", durum, faz, bulgu, kanit, tx, sonucRun, zaman) Then
        If sonucRun = runParts(0) And (durum = "BLOCK" Or durum = "ERROR") Then
            OnKontrolHazirlik = KD_ENGEL
            Exit Function
        End If
    End If
    manifest = BellekOku("MAN|" & k)
    If manifest = "" Then Exit Function
    parts = Split(manifest, vbTab)
    If UBound(parts) <> 5 Then Exit Function
    zaman = parts(5)
    If Len(zaman) <> 19 Then Exit Function
    On Error GoTo Cikis
    onayZamani = DateSerial(CInt(Left$(zaman, 4)), CInt(Mid$(zaman, 6, 2)), CInt(Mid$(zaman, 9, 2))) + _
                 TimeSerial(CInt(Mid$(zaman, 12, 2)), CInt(Mid$(zaman, 15, 2)), CInt(Right$(zaman, 2)))
    dakika = DateDiff("n", onayZamani, Now)
    If dakika < 0 Or dakika > 720 Then Exit Function
    OnKontrolHazirlik = HazirlikDurumu(k)
Cikis:
End Function


' Bir panelin hazirlik durumu: KD_ENGEL / KD_BEKLIYOR / KD_DIKKAT / KD_OK
Public Function HazirlikDurumu(ByVal k As Long) As String

    Dim durum() As String
    Dim n As Long, enKotu As Long

    KarneOku k, durum
    For n = 1 To K_SAYI
        If durum(n) = KD_ENGEL Then
            HazirlikDurumu = KD_ENGEL
            Exit Function
        End If
    Next n
    For n = 1 To K_SAYI
        If durum(n) = KD_BEKLIYOR Then
            HazirlikDurumu = KD_BEKLIYOR
            Exit Function
        End If
        If KSira(durum(n)) > enKotu Then enKotu = KSira(durum(n))
    Next n
    HazirlikDurumu = IIf(enKotu >= KSira(KD_DIKKAT), KD_DIKKAT, KD_OK)

End Function


' Aktar ve HAZIRLIK gostergesi icin tek panelin kisa etiketi
Public Function HazirlikEtiketi(ByVal k As Long) As String

    Dim durum() As String
    Dim n As Long
    Dim liste As String

    KarneOku k, durum
    Select Case HazirlikDurumu(k)
        Case KD_ENGEL
            For n = 1 To K_SAYI
                If durum(n) = KD_ENGEL Then liste = liste & "K" & n & " "
            Next n
            HazirlikEtiketi = "[ENGEL: " & Trim$(liste) & "]"
        Case KD_BEKLIYOR
            HazirlikEtiketi = "[ON KONTROL YAPILMADI]"
        Case KD_DIKKAT
            For n = 1 To K_SAYI
                If durum(n) = KD_DIKKAT Then liste = liste & "K" & n & " "
            Next n
            HazirlikEtiketi = "[HAZIR, DIKKAT: " & Trim$(liste) & "]"
        Case Else
            HazirlikEtiketi = "[HAZIR]"
    End Select

End Function


' HAZIRLIK gostergesine tiklaninca: panel panel durum
Public Sub HazirlikGoster()

    Dim pnl As Worksheet
    Dim k As Long
    Dim metin As String, etiket As String

    Set pnl = PanelSayfasi()
    If Not PanelHazirMi(pnl) Then Exit Sub

    For k = 1 To BlokSayisi(pnl)
        If Not BlokGizliMi(pnl, k) Then
            Select Case OnKontrolHazirlik(k)
                Case KD_ENGEL: etiket = TR("Engel var. Kontroller'i a#c#in.")
                Case KD_DIKKAT: etiket = TR("#On kontrol tamamland#i. Uyar#ilar#i inceleyin.")
                Case KD_OK: etiket = TR("#On kontrol tamamland#i. Sonu#clar#i inceleyin.")
                Case Else: etiket = TR("G#uncel bir #on kontrol gerekiyor.")
            End Select
            metin = metin & "PANEL " & k & IIf(DahilMi(pnl, k), " (dahil)", " (dahil degil)") & "  " & _
                    Left$(AyarMetni(pnl, k, SATIR_KAYNAK_DOSYA), 30) & vbNewLine & _
                    "   " & etiket & vbNewLine
        End If
    Next k

    MsgBox Sigdir(metin, 900), vbInformation, TR("Aktar#im haz#irl#g#i")

End Sub


' ============================================================
'  DENETIM SAYFASI  (yonetici / denetci ozeti)
'
'  Rapor ve Gecmis'ten uretilir; elle duzenlenmez. Her AKTAR ve Geri
'  Al'dan sonra kendiliginden, istenince "Denetim" butonuyla yenilenir.
'    - KPI kartlari: aktarim sayisi, etkin / geri alinan, aktarilan satir
'      ve tutar, mutabakat basari orani
'    - K1..K8 istatistigi: kac kez DIKKAT / ENGEL, en son ne zaman
'    - Son 15 aktarim: kaynak, hedef, satir, mutabakat, durum
' ============================================================
Public Sub DenetimOzeti()

    EkranKilitle
    On Error GoTo Cikis
    DenetimYaz
    EkranAc
    On Error Resume Next
    ThisWorkbook.Worksheets(SAYFA_DENETIM).Activate
    ActiveWindow.ScrollRow = 1
    ActiveWindow.DisplayGridlines = False
    On Error GoTo 0
    Exit Sub

Cikis:
    EkranAc
    Bildir BS_DIKKAT, "Denetim", "Denetim sayfasi olusturulamadi: " & Err.Number & " - " & Err.Description

End Sub


' Sessiz yenileme (Aktar / Geri Al sonunda). Hata asil islemi etkilemez.
Public Sub DenetimSessiz()
    On Error Resume Next
    DenetimYaz
    On Error GoTo 0
End Sub


Private Sub DenetimYaz()

    Dim ws As Worksheet, rpr As Worksheet
    Dim v As Variant
    Dim aktifler As Sozluk, kDikkat As Sozluk, kEngel As Sozluk, kSon As Sozluk, gorulen As Sozluk, kararlar As Sozluk
    Dim son As Long, i As Long, n As Long, r As Long, sayac As Long, rK As Long, rSurec As Long
    Dim toplamAktarim As Long, etkin As Long, geriAlinan As Long, tutuyor As Long, fark As Long
    Dim okSay As Long, okTemiz As Long, kararSay As Long, devamSay As Long
    Dim kaliteSay As Long, sureOkSay As Long, sureAkSay As Long, sureYenSay As Long
    Dim satir As Double, tutar As Double, kaliteToplam As Double, sureOk As Double, sureAk As Double, sureYen As Double
    Dim dosyaMB As Double, yedekHucre As Double
    Dim no As String, kod As String, parcalar() As String, mut As String, aciklama As String, metin As String
    Dim mutabakatOrani As Variant, kaliteOrt As Variant
    Dim aylikSatir(0 To DN_TREND_AY - 1) As Double, aylikTutar(0 To DN_TREND_AY - 1) As Double
    Dim ilkAy As Date, ay As Long
    Dim ilkTarih As Variant, sonTarih As Variant

    ilkAy = DateSerial(Year(Date), Month(Date) - DN_TREND_AY + 1, 1)
    RaporSayfasiHazirla
    Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
    Set aktifler = AktifAktarimlar()
    Set kDikkat = New Sozluk
    Set kEngel = New Sozluk
    Set kSon = New Sozluk
    Set gorulen = New Sozluk
    Set kararlar = New Sozluk

    son = rpr.Cells(rpr.Rows.Count, R_TARIH).End(xlUp).Row
    If son >= 2 Then
        v = IkiBoyutlu(rpr.Range(rpr.Cells(2, 1), rpr.Cells(son, R_SON)))
        For i = 1 To UBound(v, 1)
            If IsDate(v(i, R_TARIH)) Then
                If IsEmpty(ilkTarih) Then ilkTarih = v(i, R_TARIH)
                sonTarih = v(i, R_TARIH)
            End If
            Select Case GuvenliMetin(v(i, R_OLAY))
                Case "AKTARIM"
                    no = Trim$(GuvenliMetin(v(i, R_AKTARIM)))
                    If Not gorulen.Exists(no) Then
                        gorulen.Item(no) = True
                        toplamAktarim = toplamAktarim + 1
                        If aktifler.Exists(no) Then
                            etkin = etkin + 1
                            satir = satir + GuvenliSayi(v(i, R_SATIR))
                            If IsDate(v(i, R_TARIH)) Then
                                ay = DateDiff("m", ilkAy, CDate(v(i, R_TARIH)))
                                If ay >= 0 And ay < DN_TREND_AY Then
                                    aylikSatir(ay) = aylikSatir(ay) + GuvenliSayi(v(i, R_SATIR))
                                    If IsNumeric(v(i, R_AYLIK_TOPLAM)) Then aylikTutar(ay) = aylikTutar(ay) + CDbl(v(i, R_AYLIK_TOPLAM))
                                End If
                            End If
                            If IsNumeric(v(i, R_AYLIK_TOPLAM)) And GuvenliMetin(v(i, R_AYLIK_TOPLAM)) <> "" Then
                                tutar = tutar + CDbl(v(i, R_AYLIK_TOPLAM))
                            End If
                            If IsNumeric(v(i, R_KALITE)) And GuvenliMetin(v(i, R_KALITE)) <> "" Then
                                kaliteToplam = kaliteToplam + CDbl(v(i, R_KALITE))
                                kaliteSay = kaliteSay + 1
                            End If
                        Else
                            geriAlinan = geriAlinan + 1
                        End If
                        mut = Left$(GuvenliMetin(v(i, R_MUTABAKAT)), 8)
                        If mut = "TUTUYOR:" Then tutuyor = tutuyor + 1
                        If mut = "FARK VAR" Then fark = fark + 1
                        If IsNumeric(v(i, R_SURE_MS)) And GuvenliMetin(v(i, R_SURE_MS)) <> "" Then
                            sureAk = sureAk + CDbl(v(i, R_SURE_MS))
                            sureAkSay = sureAkSay + 1
                        End If
                    End If
                Case "KONTROL"
                    aciklama = GuvenliMetin(v(i, R_ACIKLAMA))
                    If Left$(aciklama, 12) = "On kontrol: " Then
                        okSay = okSay + 1
                        If InStr(aciklama, " 0 ENGEL, 0 DIKKAT") > 0 Then okTemiz = okTemiz + 1
                        If IsNumeric(v(i, R_SURE_MS)) And GuvenliMetin(v(i, R_SURE_MS)) <> "" Then
                            sureOk = sureOk + CDbl(v(i, R_SURE_MS))
                            sureOkSay = sureOkSay + 1
                        End If
                    End If
                Case "YENILE"
                    If IsNumeric(v(i, R_SURE_MS)) And GuvenliMetin(v(i, R_SURE_MS)) <> "" Then
                        sureYen = sureYen + CDbl(v(i, R_SURE_MS))
                        sureYenSay = sureYenSay + 1
                    End If
                Case "DIKKAT"
                    ' Onay ekrani karari (parti + panel basina bir karar)
                    no = GuvenliMetin(v(i, R_PARTI)) & "|" & GuvenliMetin(v(i, R_PANEL)) & "|" & TarihMetni(v(i, R_TARIH))
                    If Not kararlar.Exists(no) Then
                        kararlar.Item(no) = True
                        kararSay = kararSay + 1
                        If Left$(GuvenliMetin(v(i, R_KARAR)), 7) = "Okundu," Then devamSay = devamSay + 1
                    End If
            End Select
            kod = Trim$(GuvenliMetin(v(i, R_KONTROL)))
            If kod <> "" Then
                parcalar = Split(kod, " ")
                If UBound(parcalar) >= 1 Then
                    If parcalar(1) = KD_ENGEL Then
                        kEngel.Artir parcalar(0)
                    ElseIf parcalar(1) = KD_DIKKAT Then
                        kDikkat.Artir parcalar(0)
                    End If
                    kSon.Item(parcalar(0)) = TarihMetni(v(i, R_TARIH))
                End If
            End If
        Next i
    End If

    Set ws = SayfaOlustur(SAYFA_DENETIM)
    SayfaAc ws
    On Error Resume Next
    ws.Cells.ClearOutline
    On Error GoTo 0
    ws.UsedRange.UnMerge
    ws.UsedRange.Clear
    ws.Cells.Font.Name = PANEL_YAZI_TIPI
    ws.Cells.Font.Size = YZ_GOVDE
    ws.Cells.Font.Color = Palet(prMetin)
    ws.Columns(1).ColumnWidth = 2
    ws.Range(ws.Columns(2), ws.Columns(13)).ColumnWidth = 12.5
    ws.Columns(3).ColumnWidth = 22

    ' --- Baslik ---
    With ws.Cells(2, 2)
        .Value = TR("DENET#IM #OZET#I")
        .Font.Size = YZ_BASLIK
        .Font.Bold = True
    End With
    With ws.Cells(2, 5)
        .Value = TR("Reconcilia Excel ") & SURUM & IIf(IsEmpty(ilkTarih), "", TR("   #*   kay#itlar ") & _
                 Format$(ilkTarih, "dd.mm.yyyy") & " - " & Format$(sonTarih, "dd.mm.yyyy"))
        .Font.Size = YZ_DIPNOT
        .Font.Color = Palet(prIkincilMetin)
    End With
    ws.Cells(3, 2).Value = TR("Rapor ve Ge#cmi#s kay#itlar#indan her AKTAR ve Geri Al'dan sonra #uretilir; elle d#uzenlemeyin.")
    If toplamAktarim = 0 Then ws.Cells(3, 2).Value = TR("Hen#uz aktar#im yok. #Ilk AKTAR'dan sonra bu sayfa dolar.")
    ws.Cells(3, 2).Font.Size = YZ_DIPNOT
    ws.Cells(3, 2).Font.Color = Palet(prIkincilMetin)

    ' --- KPI kartlari (sayi; yerel bicim Excel'in NumberFormat cevirisiyle) ---
    KpiKart ws, 5, 2, TR("Aktar#im"), toplamAktarim, "#,##0", TR("toplam kay#it"), Palet(prMetin)
    KpiKart ws, 5, 4, TR("Etkin"), etkin, "#,##0", geriAlinan & TR(" geri al#ind#i"), Palet(prMetin)
    KpiKart ws, 5, 6, TR("Aktar#ilan sat#ir"), satir, "#,##0", TR("etkin aktar#imlar"), Palet(prMetin)
    KpiKart ws, 5, 8, TR("Aktar#ilan tutar"), tutar, "#,##0.00", TR("etkin, kaynak toplam#i"), Palet(prMetin)
    mutabakatOrani = Empty
    If tutuyor + fark > 0 Then mutabakatOrani = tutuyor / (tutuyor + fark)
    KpiKart ws, 5, 10, "Mutabakat", mutabakatOrani, "0.0%", tutuyor & " TUTUYOR  " & ChrW(183) & "  " & fark & " FARK", _
            IIf(fark > 0, Palet(prEngel), IIf(tutuyor > 0, Palet(prOk), Palet(prMetin)))
    kaliteOrt = Empty
    If kaliteSay > 0 Then kaliteOrt = Round(kaliteToplam / kaliteSay, 1)
    KpiKart ws, 5, 12, TR("Veri kalitesi"), kaliteOrt, "0", TR("hedef ") & Format$(Esik(ekKaliteHedef), "0") & _
            TR(", etkin aktar#im ort."), IIf(IsEmpty(kaliteOrt), Palet(prMetin), _
            IIf(kaliteSay > 0 And kaliteToplam / IIf(kaliteSay > 0, kaliteSay, 1) >= Esik(ekKaliteHedef), Palet(prOk), Palet(prDikkat)))

    ' --- K1..K14: adet ve bulgu orani (DN-04) ---
    r = 10
    rK = r
    ws.Cells(r, 2).Value = "KONTROL NOKTASI"
    ws.Cells(r, 4).Value = TR("D#IKKAT")
    ws.Cells(r, 5).Value = "ENGEL"
    ws.Cells(r, 6).Value = TR("Bulgu / #cal#i#st#irma")
    ws.Cells(r, 7).Value = TR("Son g#or#ulme")
    TabloBasligiBicim ws.Range(ws.Cells(r, 2), ws.Cells(r, 7))
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 3)).Merge
    ws.Range(ws.Cells(r, 4), ws.Cells(r, 6)).HorizontalAlignment = xlRight
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 7)).WrapText = True
    ws.Rows(r).RowHeight = 29
    For n = 1 To K_SAYI
        r = r + 1
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 3)).Merge
        ws.Cells(r, 2).Value = "K" & n & "   " & KontrolAdi(n)
        ws.Cells(r, 4).Value = CLng(Val(GuvenliMetin(kDikkat.Item("K" & n))))
        ws.Cells(r, 5).Value = CLng(Val(GuvenliMetin(kEngel.Item("K" & n))))
        If okSay + toplamAktarim > 0 Then
            ws.Cells(r, 6).Value = (ws.Cells(r, 4).Value + ws.Cells(r, 5).Value) / (okSay + toplamAktarim)
        Else
            ws.Cells(r, 6).Value = 0
        End If
        ws.Cells(r, 6).NumberFormat = "0%"
        ws.Cells(r, 7).Value = HucreMetni(GuvenliMetin(kSon.Item("K" & n)))
        ws.Cells(r, 7).Font.Color = Palet(prIkincilMetin)
        If ws.Cells(r, 5).Value > 0 Then
            ws.Cells(r, 5).Interior.Color = Palet(prEngelZemin): ws.Cells(r, 5).Font.Color = Palet(prEngel)
        End If
        If ws.Cells(r, 4).Value > 0 Then
            ws.Cells(r, 4).Interior.Color = Palet(prDikkatZemin): ws.Cells(r, 4).Font.Color = Palet(prDikkat)
        End If
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 7)).Borders(xlEdgeBottom).Color = Palet(prCizgi)
    Next n
    VeriCubugu ws.Range(ws.Cells(rK + 1, 6), ws.Cells(r, 6))

    ' --- Surec metrikleri (INCELEME 3.5) ---
    r = r + 2
    rSurec = r
    ws.Cells(r, 2).Value = TR("S#URE#C METR#IKLER#I")
    ws.Cells(r, 4).Value = TR("DE#GER")
    TabloBasligiBicim ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 3)).Merge
    MetrikSatiri ws, r + 1, TR("#Ilk ge#ci#s verimi (bulgusuz #On Kontrol)"), Oran(okTemiz, okSay), "0%", okTemiz & " / " & okSay
    MetrikSatiri ws, r + 2, TR("Ge#cersiz k#ilma (D#IKKAT'te devam)"), Oran(devamSay, kararSay), "0%", devamSay & " / " & kararSay
    MetrikSatiri ws, r + 3, TR("Geri alma oran#i"), Oran(geriAlinan, toplamAktarim), "0%", geriAlinan & " / " & toplamAktarim
    MetrikSatiri ws, r + 4, TR("Ortalama #On Kontrol (sn)"), Ortalama(sureOk, sureOkSay, 1000), "0.0", sureOkSay & TR(" #cal#i#st#irma")
    MetrikSatiri ws, r + 5, TR("Ortalama AKTAR (sn)"), Ortalama(sureAk, sureAkSay, 1000), "0.0", sureAkSay & TR(" aktar#im")
    MetrikSatiri ws, r + 6, TR("Ortalama Yenile (sn)"), Ortalama(sureYen, sureYenSay, 1000), "0.0", sureYenSay & TR(" #cal#i#st#irma")
    dosyaMB = 0
    On Error Resume Next
    If ThisWorkbook.Path <> "" And InStr(ThisWorkbook.FullName, "://") = 0 Then dosyaMB = FileLen(ThisWorkbook.FullName) / 1048576
    If SayfaVarMi(SAYFA_YEDEK) Then yedekHucre = Application.WorksheetFunction.CountA(ThisWorkbook.Worksheets(SAYFA_YEDEK).UsedRange)
    On Error GoTo 0
    MetrikSatiri ws, r + 7, TR("Dosya boyutu (MB, son kay#it)"), dosyaMB, "0.0", TR("uyar#i > ") & Format$(Esik(ekDosyaMB), "0")
    If dosyaMB > Esik(ekDosyaMB) Then ws.Cells(r + 7, 4).Font.Color = Palet(prDikkat)
    MetrikSatiri ws, r + 8, TR("Yedek (dolu h#ucre)"), yedekHucre, "#,##0", TR("son ") & Format$(Esik(ekYedekParti), "0") & " parti"

    ' --- Esikler: varsayilandan farkli olanlar (denetci seffafligi) ---
    ws.Cells(rSurec, 8).Value = TR("E#S#IKLER (varsay#ilandan farkl#i)")
    TabloBasligiBicim ws.Range(ws.Cells(rSurec, 8), ws.Cells(rSurec, 13))
    metin = EsikFarklari()
    If metin = "" Then metin = TR("T#um e#sikler varsay#ilan de#gerinde (Ayarlar sayfas#i).")
    With ws.Range(ws.Cells(rSurec + 1, 8), ws.Cells(rSurec + 8, 13))
        .Merge
        .Value = HucreMetni(metin)
        .WrapText = True
        .VerticalAlignment = xlTop
        .Font.Size = YZ_DIPNOT
        .Font.Color = Palet(prIkincilMetin)
    End With

    ' --- Son 10 aktarim ---
    r = rSurec + 10
    BaslikSatiri ws, r, Array("TARIH", TR("KAYNAK (ayl#ik)"), "HEDEF (ana dosya)", "PANEL", "PARTI", _
                              TR("AKTARIM NO"), TR("SATIR"), "AYLIK TOPLAM", "MUTABAKAT", "DURUM", TR("KAL#ITE"), TR("KULLANICI"))
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 13)).WrapText = True
    ws.Rows(r).RowHeight = 29
    ws.Range(ws.Cells(r, 5), ws.Cells(r, 9)).HorizontalAlignment = xlRight
    If son >= 2 Then
        For i = UBound(v, 1) To 1 Step -1
            If GuvenliMetin(v(i, R_OLAY)) = "AKTARIM" And sayac < 10 Then
                sayac = sayac + 1
                r = r + 1
                no = Trim$(GuvenliMetin(v(i, R_AKTARIM)))
                ws.Cells(r, 2).Value = TarihMetni(v(i, R_TARIH))
                ws.Cells(r, 3).Value = HucreMetni(GuvenliMetin(v(i, R_KAYNAK_DOSYA)) & " / " & GuvenliMetin(v(i, R_KAYNAK_SAYFA)))
                ws.Cells(r, 4).Value = HucreMetni(GuvenliMetin(v(i, R_HEDEF_DOSYA)))
                ws.Cells(r, 5).Value = v(i, R_PANEL)
                ws.Cells(r, 6).Value = v(i, R_PARTI)
                ws.Cells(r, 7).Value = v(i, R_AKTARIM)
                ws.Cells(r, 8).Value = v(i, R_SATIR)
                ws.Cells(r, 8).NumberFormat = "#,##0"
                ws.Cells(r, 9).Value = v(i, R_AYLIK_TOPLAM)
                ws.Cells(r, 9).NumberFormat = "#,##0.00"
                mut = Left$(GuvenliMetin(v(i, R_MUTABAKAT)), 8)
                ws.Cells(r, 10).Value = IIf(mut = "TUTUYOR:", "TUTUYOR", IIf(mut = "FARK VAR", "FARK VAR", ChrW(8211)))
                If mut = "TUTUYOR:" Then ws.Cells(r, 10).Font.Color = Palet(prOk)
                If mut = "FARK VAR" Then
                    ws.Cells(r, 10).Interior.Color = Palet(prEngelZemin)
                    ws.Cells(r, 10).Font.Color = Palet(prEngel)
                End If
                ws.Cells(r, 11).Value = IIf(aktifler.Exists(no), "ETKIN", "GERI ALINDI")
                ws.Cells(r, 12).Value = v(i, R_KALITE)
                ws.Cells(r, 12).NumberFormat = "0"
                If Not aktifler.Exists(no) Then ws.Range(ws.Cells(r, 2), ws.Cells(r, 13)).Font.Color = Palet(prPasifMetin)
                ws.Cells(r, 13).Value = HucreMetni(GuvenliMetin(v(i, R_KULLANICI)))
                ws.Range(ws.Cells(r, 2), ws.Cells(r, 13)).Borders(xlEdgeBottom).Color = Palet(prCizgi)
            End If
        Next i
    End If
    If sayac = 0 Then ws.Cells(r + 1, 2).Value = TR("Hen#uz aktar#im yok.")

    DenetimTrend ws, ilkAy, aylikSatir, aylikTutar, rK, rK + K_SAYI
    With ws.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .PrintArea = ws.Range(ws.Cells(2, 2), ws.Cells(r + 1, 13)).Address
        .LeftHeader = "&F"
        .RightHeader = "&D"
        .CenterFooter = "&P / &N"
    End With
    ws.Tab.Color = Palet(prMarka)
    SayfaKilitle ws
    KontrolKataloguYaz kEngel, kDikkat, kSon, (toplamAktarim > 0 Or okSay > 0)

End Sub


Public Sub KontrollerAc()
    EkranKilitle
    On Error GoTo Cikis
    KontrolKataloguYaz
    ThisWorkbook.Worksheets(SAYFA_KONTROLLER).Activate
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
Cikis:
    EkranAc
End Sub


Public Sub KontrolKataloguYaz(Optional ByVal kEngel As Sozluk = Nothing, Optional ByVal kDikkat As Sozluk = Nothing, _
                              Optional ByVal kSon As Sozluk = Nothing, Optional ByVal hasRuns As Boolean = False)
    Dim ws As Worksheet, pnl As Worksheet, r As Long, n As Long, eskiAktif As Object
    Dim kodlar As Variant, adlar As Variant, fazlar As Variant, onemler As Variant, aciklamalar As Variant
    Dim stDurum As String, sembol As String, fg As Long, bg As Long, bulguSay As Long
    Dim aktifK As Long, kanitMetni As String, aciklamaMetni As String, stFaz As String
    Dim runHam As String, runParca() As String, runId As String, runFaz As String, runTxId As String, runZaman As String
    Dim staleHam As String, staleParca() As String, staleSebep As String, staleZaman As String
    Dim recOk As Boolean, recDurum As String, recFaz As String, recBulgu As Long
    Dim recKanit As String, recTxId As String, recRunId As String, recZaman As String
    Dim k29Durum As String, k29Bulgu As Long, k29Kanit As String, k29Engel As String

    On Error Resume Next
    Set eskiAktif = ActiveSheet
    On Error GoTo 0
    Set ws = SayfaOlustur(SAYFA_KONTROLLER)
    SayfaAc ws
    ws.UsedRange.UnMerge
    ws.UsedRange.Clear
    ws.Cells.Font.Name = PANEL_YAZI_TIPI
    ws.Cells.Font.Size = YZ_GOVDE
    ws.Cells.Font.Color = Palet(prMetin)

    ws.Range("B2:I2").Merge
    ws.Range("B3:I3").Merge
    ws.Range("B4:I4").Merge
    ws.Cells(2, 2).Value = "K01-K30 KONTROL KATALOGU VE CANLI DURUM"
    ws.Cells(2, 2).Font.Size = YZ_BASLIK
    ws.Cells(2, 2).Font.Bold = True
    ws.Cells(2, 2).Font.Color = Palet(prMarka)
    ws.Cells(3, 2).Value = "Her kontrol yalnizca gercek yurutme kanitina dayanir; calismayan veya gecersizlenen kontroller NOT_RUN gosterilir."
    ws.Cells(3, 2).Font.Size = YZ_DIPNOT
    ws.Cells(3, 2).Font.Color = Palet(prIkincilMetin)

    aktifK = AktifBlok()
    Set pnl = PanelSayfasi()
    If Not eskiAktif Is pnl And g_SonAktifBlok > 0 Then aktifK = g_SonAktifBlok
    If aktifK < 1 Or aktifK > MAX_BLOK Then aktifK = 1

    runHam = BellekOku("KRUN|" & aktifK)
    If runHam <> "" Then
        runParca = Split(runHam, vbTab)
        runId = Trim$(runParca(0))
        If UBound(runParca) >= 1 Then runFaz = runParca(1)
        If UBound(runParca) >= 2 Then runTxId = runParca(2)
        If UBound(runParca) >= 3 Then runZaman = runParca(3)
    End If

    staleHam = BellekOku("KSTALE|" & aktifK)
    If staleHam <> "" Then
        staleParca = Split(staleHam, vbTab)
        staleSebep = staleParca(0)
        If UBound(staleParca) >= 1 Then staleZaman = staleParca(1)
        ws.Cells(4, 2).Value = "PANEL " & aktifK & "  |  DURUM: BAYAT (yeniden On Kontrol gerekir: " & staleSebep & IIf(staleZaman <> "", " - " & staleZaman, "") & ")"
        ws.Cells(4, 2).Font.Color = Palet(prDikkat)
    ElseIf runId <> "" Then
        ws.Cells(4, 2).Value = "PANEL " & aktifK & "  |  FAZ: " & runFaz & "  |  RUN: " & Left$(runId, 8) & _
                               IIf(runTxId <> "", "  |  TX: " & Left$(runTxId, 8), "") & "  |  ZAMAN: " & runZaman
        ws.Cells(4, 2).Font.Color = Palet(prMarka)
    Else
        ws.Cells(4, 2).Value = "PANEL " & aktifK & "  |  Henuz On Kontrol veya AKTAR calistirilmadi"
        ws.Cells(4, 2).Font.Color = Palet(prIkincilMetin)
    End If
    ws.Cells(4, 2).Font.Size = YZ_DIPNOT
    ws.Cells(4, 2).Font.Bold = True
    ws.Range("B3:I4").WrapText = True
    ws.Rows(2).RowHeight = 22
    ws.Rows(3).RowHeight = 17
    ws.Rows(4).RowHeight = 28

    r = 5
    ws.Cells(r, 2).Value = "KOD"
    ws.Cells(r, 3).Value = "KONTROL ADI"
    ws.Cells(r, 4).Value = "FAZ"
    ws.Cells(r, 5).Value = "ONEM"
    ws.Cells(r, 6).Value = "DURUM"
    ws.Cells(r, 7).Value = "BULGU"
    ws.Cells(r, 8).Value = "UYGULANABILIRLIK / ACIKLAMA"
    ws.Cells(r, 9).Value = "KANIT / NOT"
    TabloBasligiBicim ws.Range(ws.Cells(r, 2), ws.Cells(r, 9))

    kodlar = Array("K01", "K02", "K03", "K04", "K05", "K06", "K07", "K08", "K09", "K10", _
                   "K11", "K12", "K13", "K14", "K15", "K16", "K17", "K18", "K19", "K20", _
                   "K21", "K22", "K23", "K24", "K25", "K26", "K27", "K28", "K29", "K30")
    fazlar = Array("PREFLIGHT", "PREFLIGHT", "PREFLIGHT", "PREFLIGHT", "PREFLIGHT", _
                   "PREFLIGHT", "PREFLIGHT", "PREFLIGHT", "PREFLIGHT", "PREFLIGHT", _
                   "PREFLIGHT", "PREFLIGHT", "COMMIT", "PREFLIGHT", "PREFLIGHT", _
                   "PREFLIGHT", "PREFLIGHT", "PREFLIGHT", "PREFLIGHT", "PREFLIGHT", _
                   "PREFLIGHT", "PREFLIGHT", "PREFLIGHT", "COMMIT", "PREFLIGHT", _
                   "PREFLIGHT", "PREFLIGHT", "PREFLIGHT", "AUDIT", "COMMIT")
    onemler = Array("BLOCK", "WARN", "WARN", "BLOCK", "WARN", _
                    "WARN", "BLOCK", "WARN", "BLOCK", "WARN", _
                    "WARN", "WARN", "BLOCK", "BLOCK", "BLOCK", _
                    "BLOCK", "BLOCK", "BLOCK", "BLOCK", "WARN", _
                    "BLOCK", "BLOCK", "WARN", "BLOCK", "WARN", _
                    "BLOCK", "BLOCK", "BLOCK", "BLOCK", "BLOCK")
    adlar = Array("Dosya, Baslik & Hedef", "Mukerrer Aktarim", "Son Satir & Kuyruk", "Zorunlu (Yesil) Sutun", "Veri Tipi & Sabit Deger", _
                  "Bicim & Kod Korumasi", "Tutar & 4'lu Mutabakat", "Hasar / Ihbar Tarihi", "Anahtar Tekilligi", "Donem Tutarliligi", _
                  "Makulluk & Aykiri Deger", "Sema & Kod Kaymasi", "Katmanli Mutabakat", "Kaynak Butunlugu & Soy", "Satir Hizalama (Lockstep)", _
                  "Islem Hazirligi & Kilit", "OOXML Paket Guvenligi", "Para Birimi & FX Politikasi", "Kesin Decimal Siniri", "Referans Kontrol Butunlugu", _
                  "Formul Enjeksiyonu & Harici Bag", "Donem Anlik Goruntu Korumasi", "Genisletilmis Aktueryal Kronoloji", "Hedef & Ozet Butunlugu", "Gozlem Ufku Kapsami", _
                  "Ozel Kilit & Depolama Sinifi", "Kapasite & Satir Limiti", "Politika & Manifesto Butunlugu", "Denetim Zinciri & Yedek Tutari", "Yazim Sonrasi Disk Dogrulama")
    aciklamalar = Array( _
        "Panel kaynak/hedef kitap, sayfa, baslik ve eslesme hazirligi", "Ayni kaynagin veya ayni icerik izinin mukerrer aktarim taramasi", _
        "Kaynak son satir, bos ayirici ve alt toplam kuyruk denetimi", "Zorunlu (yesil/meta) hedef sutunlar ve bos hucre tamligi", _
        "Kaynak/hedef veri tipi uyumu ve sabit deger tutarliligi", "Bastaki sifir, 16+ hane kod ve gorunum tasmasi korumasi", _
        "Sayisal tutar sutunlari tamligi ve yazim sonrasi Decimal mutabakat", "Hasar ve ihbar tarih kronolojisi (ihbar >= hasar)", _
        "Anahtar sutun tekilligi ve tam satir kopya tespiti", "Raporlama donemi ve tarih alt/ust ufuk sinirlari", _
        "Z-skor, buyuk hasar ve Benford ilk hane makullugu", "Profil/onceki aktarim sema farki ve yeni/kayip kirilim kodlari", _
        "Kirilim bazli satir ve Decimal tutar katmanli mutabakati (COMMIT)", "Kaynak icerik SHA-256 ve onay manifestosu TOCTOU denetimi", _
        "Tum eslesen sutunlarda esit baslangic satiri (strict lockstep)", "Bekleyen kurtarma kaydi, kilit uygunlugu ve manifesto hazirligi", _
        "OOXML ZIP/XXE denetimi Studio motoruna ozgudur", "ISO-4217 para birimi ve karisik doviz engeli", _
        "Tutar sutunlarinda kesin Decimal ayristirma ve hata/boolean/tarih reddi", "Harici referans kod tablosu capraz dogrulamasi (Studio motoru)", _
        "DDE/WEBSERVICE/dis baglanti formulu reddi ve tetikleyici kacisi", "Anlik goruntu / artimli donem cakismasi (Studio motoru)", _
        "Police baslangic/bitis ve odeme tarihi genisletilmis kronolojisi", "Yazilan kayitlarin R2-CELL-v1 SHA-256 geri okuma esitligi (COMMIT)", _
        "Gozlem ufku ve donem kapsami denetimi", "Windows hedef kilidi, dogrulanmis yerel depolama ve salt-okunur kapisi", _
        "Excel 1.048.576 satir kapasite siniri kontrolu", "Esik/politika guvenlik sinirlari ([0, 0.01] tolerans vb.) kontrolu", _
        "Rapor denetim hash zinciri (AUDIT_HEAD) ve Geri Al parmak izi butunlugu", "Yazim sonrasi hedef aralik SHA-256 geri okuma ve kayit durumu (COMMIT)")

    K29DenetimZinciriDogrula k29Durum, k29Bulgu, k29Kanit
    k29Engel = BellekOku("K29_ENGEL")

    For n = 0 To 29
        r = 6 + n
        bulguSay = 0
        kanitMetni = ""
        aciklamaMetni = aciklamalar(n)
        stFaz = fazlar(n)
        stDurum = "NOT_RUN"

        If n + 1 = 17 Or n + 1 = 20 Or n + 1 = 22 Then
            stDurum = "NOT_APPLICABLE"
            If n + 1 = 17 Then
                kanitMetni = "OOXML ZIP/XXE taramasi Studio motoruna ozgudur; Excel yerel Workbook API kullanir"
            ElseIf n + 1 = 20 Then
                kanitMetni = "Excel surumunde harici referans kod tablosu tanimli degil"
            Else
                kanitMetni = "Excel surumunde anlik/artimli donem semantigi yapilandirilmamis"
            End If
        ElseIf n + 1 = 29 Then
            If k29Durum = "BLOCK" Or k29Durum = "ERROR" Then
                stDurum = k29Durum
                bulguSay = k29Bulgu
                kanitMetni = k29Kanit
            ElseIf k29Engel <> "" Then
                stDurum = "BLOCK"
                bulguSay = 1
                kanitMetni = k29Engel
            Else
                stDurum = k29Durum
                bulguSay = k29Bulgu
                kanitMetni = k29Kanit
            End If
        ElseIf staleHam <> "" Then
            stDurum = "NOT_RUN"
            bulguSay = 0
            kanitMetni = "Bayat (yeniden calistirilmali): " & staleSebep
        ElseIf runId = "" Then
            stDurum = "NOT_RUN"
            bulguSay = 0
            kanitMetni = "Bu panel icin henuz On Kontrol veya AKTAR calistirilmadi"
        Else
            recOk = KontrolSonucOku(aktifK, kodlar(n), recDurum, recFaz, recBulgu, recKanit, recTxId, recRunId, recZaman)
            If recOk And recRunId = runId Then
                stDurum = recDurum
                If recFaz <> "" Then stFaz = recFaz
                bulguSay = recBulgu
                kanitMetni = recKanit
                If stDurum = "PASS" And runId <> "" Then
                    kanitMetni = kanitMetni & " [run=" & Left$(runId, 8) & IIf(recTxId <> "", ", tx=" & Left$(recTxId, 8), "") & "]"
                End If
            Else
                stDurum = "NOT_RUN"
                bulguSay = 0
                If n + 1 = 13 Or n + 1 = 24 Or n + 1 = 30 Then
                    kanitMetni = "COMMIT fazinda AKTAR sirasinda calisir (run=" & Left$(runId, 8) & ")"
                Else
                    kanitMetni = "Bu calistirmada yurutulmedi (run=" & Left$(runId, 8) & ")"
                End If
            End If
        End If

        Select Case stDurum
            Case "PASS":           sembol = ChrW(10003) & " PASS":           fg = Palet(prOk):          bg = Palet(prOkZemin)
            Case "WARN":           sembol = "! WARN":                        fg = Palet(prDikkat):      bg = Palet(prDikkatZemin)
            Case "BLOCK", "ERROR": sembol = ChrW(10005) & " " & stDurum:     fg = Palet(prEngel):       bg = Palet(prEngelZemin)
            Case "NOT_APPLICABLE": sembol = ChrW(8211) & " NOT_APPLICABLE":  fg = Palet(prPasifMetin):  bg = Palet(prYuzey)
            Case Else:             sembol = ChrW(9675) & " NOT_RUN":         fg = Palet(prIkincilMetin): bg = Palet(prZemin)
        End Select

        ws.Cells(r, 2).Value = kodlar(n)
        ws.Cells(r, 2).Font.Bold = True
        ws.Cells(r, 3).Value = adlar(n)
        ws.Cells(r, 4).Value = stFaz
        ws.Cells(r, 5).Value = onemler(n)
        ws.Cells(r, 6).Value = sembol
        ws.Cells(r, 6).Font.Color = fg
        ws.Cells(r, 6).Interior.Color = bg
        ws.Cells(r, 6).Font.Bold = True
        ws.Cells(r, 7).Value = bulguSay
        ws.Cells(r, 8).Value = aciklamaMetni
        ws.Cells(r, 9).Value = HucreMetni(kanitMetni)
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 9)).Borders(xlEdgeBottom).Color = Palet(prCizgi)
    Next n

    ws.Columns(1).ColumnWidth = 2
    ws.Columns(2).ColumnWidth = 7
    ws.Columns(3).ColumnWidth = 24
    ws.Columns(4).ColumnWidth = 12
    ws.Columns(5).ColumnWidth = 8
    ws.Columns(6).ColumnWidth = 18
    ws.Columns(7).ColumnWidth = 7
    ws.Columns(8).ColumnWidth = 31
    ws.Columns(9).ColumnWidth = 29
    With ws.Range("B5:I35")
        .WrapText = True
        .VerticalAlignment = xlCenter
        .Rows.AutoFit
    End With
    ws.Tab.Color = Palet(prVurgu)
    On Error Resume Next
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.Zoom = 90
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitColumn = 0
    ActiveWindow.SplitRow = 5
    ActiveWindow.FreezePanes = True
    If Not eskiAktif Is Nothing Then
        If eskiAktif.Visible = xlSheetVisible Then eskiAktif.Activate
    End If
    On Error GoTo 0
    SayfaKilitle ws
    If Not pnl Is Nothing Then HazirlikGuncelle pnl
End Sub


Private Function Oran(ByVal pay As Double, ByVal payda As Double) As Variant
    If payda > 0 Then
        Oran = pay / payda
    Else
        Oran = Empty
    End If
End Function


Private Function Ortalama(ByVal toplam As Double, ByVal adet As Long, ByVal bolen As Double) As Variant
    If adet > 0 Then
        Ortalama = toplam / adet / bolen
    Else
        Ortalama = Empty
    End If
End Function


Private Sub MetrikSatiri(ByVal ws As Worksheet, ByVal r As Long, ByVal ad As String, ByVal deger As Variant, _
                         ByVal bicim As String, ByVal aciklama As String)
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 3)).Merge
    ws.Cells(r, 2).Value = ad
    ws.Cells(r, 4).Value2 = deger
    ws.Cells(r, 4).NumberFormat = bicim
    ws.Cells(r, 4).Font.Bold = True
    ws.Cells(r, 5).NumberFormat = "@"
    ws.Cells(r, 5).Value = HucreMetni(aciklama)
    ws.Cells(r, 5).Font.Size = YZ_DIPNOT
    ws.Cells(r, 5).Font.Color = Palet(prIkincilMetin)
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 4)).Borders(xlEdgeBottom).Color = Palet(prCizgi)
End Sub


' DN-04: oran sutununa yerel veri cubugu (marka rengi, yalniz dolgu)
Private Sub VeriCubugu(ByVal rng As Range)
    Dim cubuk As Object
    On Error Resume Next
    rng.FormatConditions.Delete
    Set cubuk = rng.FormatConditions.AddDatabar
    cubuk.MinPoint.Modify newtype:=xlConditionValueNumber, newvalue:=0
    cubuk.MaxPoint.Modify newtype:=xlConditionValueNumber, newvalue:=1
    cubuk.BarColor.Color = Palet(prMarkaZemin)
    cubuk.BarFillType = 0
    On Error GoTo 0
End Sub


Private Sub KpiKart(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal baslik As String, _
                    ByVal deger As Variant, ByVal bicim As String, ByVal alt As String, ByVal renk As Long)

    Dim rng As Range

    Set rng = ws.Range(ws.Cells(r, c), ws.Cells(r + 2, c + 1))
    rng.Interior.Color = Palet(prYuzey)
    KartCercevesi rng
    With ws.Range(ws.Cells(r, c), ws.Cells(r, c + 1))
        .Merge
        .Value = baslik
        .Font.Size = YZ_DIPNOT
        .Font.Bold = True
        .Font.Color = Palet(prIkincilMetin)
        .IndentLevel = 1
    End With
    With ws.Range(ws.Cells(r + 1, c), ws.Cells(r + 1, c + 1))
        .Merge
        .Value2 = deger
        .NumberFormat = bicim
        .HorizontalAlignment = xlLeft
        .Font.Size = YZ_GOSTERGE
        .Font.Bold = True
        .Font.Color = renk
        .IndentLevel = 1
    End With
    If IsEmpty(deger) Then ws.Cells(r + 1, c).Value = ChrW(8211)
    ws.Rows(r + 1).RowHeight = 26
    With ws.Range(ws.Cells(r + 2, c), ws.Cells(r + 2, c + 1))
        .Merge
        .Value = HucreMetni(alt)
        .Font.Size = YZ_DIPNOT
        .Font.Color = Palet(prIkincilMetin)
        .IndentLevel = 1
    End With

End Sub


Private Sub BaslikSatiri(ByVal ws As Worksheet, ByVal r As Long, ByVal basliklar As Variant)
    Dim i As Long
    For i = 0 To UBound(basliklar)
        ws.Cells(r, 2 + i).Value = basliklar(i)
    Next i
    TabloBasligiBicim ws.Range(ws.Cells(r, 2), ws.Cells(r, 2 + UBound(basliklar)))
End Sub

Private Sub DenetimTrend(ByVal ws As Worksheet, ByVal ilkAy As Date, satir() As Double, tutar() As Double, _
                         ByVal ustSatir As Long, ByVal altSatir As Long)
    Dim i As Long, r As Long, c As Long, grafik As ChartObject
    Dim veriVar As Boolean
    r = DN_TREND_SATIR: c = DN_TREND_SUTUN
    For i = ws.ChartObjects.Count To 1 Step -1
        If ws.ChartObjects(i).Name = DN_TREND_GRAFIK Then ws.ChartObjects(i).Delete
    Next i
    For i = 0 To DN_TREND_AY - 1
        If satir(i) > 0 Then veriVar = True
    Next i
    If Not veriVar Then
        With ws.Range(ws.Cells(ustSatir, DN_TREND_GRAFIK_SUTUN), ws.Cells(ustSatir, 13))
            .Merge
            .Value = TR("Son 12 ayda etkin aktar#im yok.")
            .Font.Color = Palet(prIkincilMetin)
        End With
        Exit Sub
    End If
    ws.Cells(r, c).Value = "AY"
    ws.Cells(r, c + 1).Value = TR("Aktar#ilan sat#ir")
    ws.Cells(r, c + 2).Value = TR("Tutar")
    For i = 0 To DN_TREND_AY - 1
        ws.Cells(r + i + 1, c).Value = DateAdd("m", i, ilkAy)
        ws.Cells(r + i + 1, c).NumberFormat = "mmm yy"
        ws.Cells(r + i + 1, c + 1).Value2 = satir(i)
        ws.Cells(r + i + 1, c + 2).Value2 = tutar(i)
    Next i
    Set grafik = ws.ChartObjects.Add(ws.Cells(ustSatir, DN_TREND_GRAFIK_SUTUN).Left + 6, ws.Cells(ustSatir, DN_TREND_GRAFIK_SUTUN).Top, _
                  ws.Range(ws.Cells(ustSatir, DN_TREND_GRAFIK_SUTUN), ws.Cells(ustSatir, 13)).Width - 6, _
                  ws.Range(ws.Cells(ustSatir, 1), ws.Cells(altSatir, 1)).Height)
    grafik.Name = DN_TREND_GRAFIK
    With grafik.Chart
        .ChartType = xlColumnClustered
        .SetSourceData ws.Range(ws.Cells(r, c), ws.Cells(r + DN_TREND_AY, c + 2))
        .SeriesCollection(2).ChartType = xlLine
        .SeriesCollection(2).AxisGroup = xlSecondary
        .SeriesCollection(1).Format.Fill.ForeColor.RGB = Palet(prMarka)
        .SeriesCollection(2).Format.Line.ForeColor.RGB = Palet(prIkincilMetin)
        .SeriesCollection(2).Format.Line.Weight = 2
        .HasTitle = True
        .ChartTitle.Text = TR("Son 12 ay  #*  etkin aktar#imlar (s#utun: sat#ir, #cizgi: tutar)")
        .Legend.Position = xlLegendPositionBottom
        .ChartTitle.Font.Size = YZ_GOVDE
        .ChartTitle.Font.Bold = True
        .ChartArea.Font.Name = PANEL_YAZI_TIPI
        .ChartArea.Font.Size = YZ_DIPNOT
        .ChartArea.Format.Line.Visible = 0
        .PlotVisibleOnly = False
    End With
    ws.Range(ws.Columns(c), ws.Columns(c + 2)).Hidden = True
End Sub
