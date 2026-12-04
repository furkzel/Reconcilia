Attribute VB_Name = "M07_Kayit"
Option Explicit

' ============================================================
' AKTARIM PANELI  v1.0  -  M07_Kayit  (GERI AL, GECMIS, RAPOR)
'
'   GeriAl        : IKI ASAMALI, ATOMIK geri alma
'                   1) butun kayitlar dogrulanir: dosya acik mi, salt
'                      okunur mu, baslik ayni mi, PARMAK IZI tutuyor mu
'                      (aktarimdan sonra satir eklenip silindiyse yakalanir)
'                   2) ancak hepsi gecerse hucreler temizlenir; uzerine
'                      yazilmis hucreler (yama) YEDEKTEN geri yuklenir
'   Gecmis        : Geri Al'in defteri (sutun basina bir satir) - ELLE
'                   DEGISTIRILMEZ
'   Rapor         : insanlar icin olay gunlugu
'   Yedek (gizli) : uzerine yazilan eski degerler
'   TutarMutabakatiSon : son aktif aktarimin tutarini simdi yeniden kontrol eder
' ============================================================

Private Const YEDEK_ONEK As String = "A"
Private Const IMZA_YOK As String = ""


' ============================================================
'  GERI AL
' ============================================================
Public Sub GeriAl()

    Dim pnl As Worksheet, gec As Worksheet, hedefWs As Worksheet
    Dim hedefWb As Workbook
    Dim v As Variant
    Dim gecSon As Long, i As Long, k As Long, son As Long, t As Long, c As Long
    Dim sonParti As Long, sonAktarim As Long, partiAdet As Long
    Dim partiModu As Boolean
    Dim isaretli As Sozluk, isaretSayisi As Long
    Dim metin As String, sutunHarf As String, sorun As String, imzaFarki As String
    Dim hNo As Long, gNo As Long, ilkS As Long, sonS As Long
    Dim cevap As VbMsgBoxResult
    Dim secilen() As Long, secilenSay As Long
    Dim hedefler() As Worksheet, sutunlar() As Long
    Dim kayitliAd As String, mevcutAd As String, kayitliImza As String, yedekRef As String
    Dim yapan As String, yapanTarih As String, baskasi As Boolean
    Dim temizlenen As Long, geriYuklenen As Long, enKucukIlk As Long, enBuyukSon As Long
    Dim sonHedefWs As Worksheet, sonHedefWb As Workbook
    Dim yeniSonSatir As Long
    Dim hataMetni As String
    Dim kilitSahip As String, kilitZaman As String, kilitNotu As String
    Dim kilitli As Collection, hedefAnahtarlari As Sozluk, kilitliWb As Workbook
    Dim txIds() As String, kapanan() As Boolean, beklenenIz() As String
    Dim diskWb As Workbook, diskWs As Worksheet, diskYol As String
    Dim yazBasladi As Boolean, b As Long, dogrulama As String

    If Not ExcelYazmayaHazir() Then Exit Sub
    Set pnl = PanelSayfasi()
    GecmisSayfasiHazirla
    Set gec = ThisWorkbook.Worksheets(SAYFA_GECMIS)

    gecSon = gec.Cells(gec.Rows.Count, G_PARTI).End(xlUp).Row
    If gecSon < 2 Then
        Bildir BS_BILGI, "Aktarim Paneli", "Gecmis kaydi yok, geri alinacak aktarim bulunamadi."
        Exit Sub
    End If
    v = IkiBoyutlu(gec.Range(gec.Cells(2, 1), gec.Cells(gecSon, G_SON_SUTUN)))

    ' --- Aktif (geri alinmamis) en son parti ve aktarim ---
    For i = 1 To UBound(v, 1)
        If AktifMi(v(i, G_DURUM)) Then
            If GuvenliSayi(v(i, G_PARTI)) > sonParti Then sonParti = GuvenliSayi(v(i, G_PARTI))
        End If
    Next i
    If sonParti = 0 Then
        Bildir BS_BILGI, "Aktarim Paneli", "Geri alinabilecek aktif aktarim yok."
        Exit Sub
    End If
    For i = 1 To UBound(v, 1)
        If AktifMi(v(i, G_DURUM)) And GuvenliSayi(v(i, G_PARTI)) = sonParti Then
            If GuvenliSayi(v(i, G_AKTARIM)) > sonAktarim Then sonAktarim = GuvenliSayi(v(i, G_AKTARIM))
        End If
    Next i

    partiAdet = PartiAktarimSayisi(v, sonParti)
    If partiAdet > 1 Then
        cevap = MsgBox("Son parti (" & sonParti & ") " & partiAdet & " ayri aktarim iceriyor." & vbNewLine & vbNewLine & _
                       "EVET  = partinin TAMAMINI geri al" & vbNewLine & _
                       "HAYIR = sadece SON aktarimi geri al" & vbNewLine & _
                       "IPTAL = vazgec", vbYesNoCancel + vbQuestion, "Geri Al")
        If cevap = vbCancel Then Exit Sub
        partiModu = (cevap = vbYes)
    End If

    ' --- Panelde SEC isaretli hedef sutunlari (varsa yalnizca onlar) ---
    Set isaretli = New Sozluk
    If Not pnl Is Nothing Then
        If PanelDuzeniGuncel() Then
            For k = 1 To BlokSayisi(pnl)
                c = BlokSutun(k)
                son = BlokSonSatir(pnl, k)
                For i = ILK_SATIR To son
                    If IslemSecili(pnl.Cells(i, c + OFS_ISLEM).Value) Then
                        hNo = SutunNo(pnl.Cells(i, c + OFS_HEDEF).Value)
                        If hNo > 0 Then
                            isaretli.Item(BH(SutunHarfi(hNo))) = True
                            isaretSayisi = isaretSayisi + 1
                        End If
                    End If
                Next i
            Next k
        End If
    End If

    ' --- 1. ASAMA: geri alinacak kayitlari topla ve HEPSINI DOGRULA ---
    ReDim secilen(1 To UBound(v, 1))
    ReDim hedefler(1 To UBound(v, 1))
    ReDim sutunlar(1 To UBound(v, 1))

    For i = 1 To UBound(v, 1)
        If GeriAlinacakMi(v, i, sonParti, sonAktarim, partiModu) Then
            sutunHarf = BH(Trim$(GuvenliMetin(v(i, G_HEDEF_SUTUN))))
            If isaretSayisi = 0 Or isaretli.Exists(sutunHarf) Then

                Set hedefWb = DosyaBul(v(i, G_HEDEF_DOSYA))
                Set hedefWs = SayfaBul(hedefWb, v(i, G_HEDEF_SAYFA))
                gNo = SutunNo(sutunHarf)
                ilkS = GuvenliSayi(v(i, G_ILK))
                sonS = GuvenliSayi(v(i, G_SON))

                If hedefWb Is Nothing Then
                    sorun = sorun & "- Ana dosya acik degil: " & GuvenliMetin(v(i, G_HEDEF_DOSYA)) & vbNewLine
                ElseIf hedefWs Is Nothing Then
                    sorun = sorun & "- Sayfa bulunamadi: " & GuvenliMetin(v(i, G_HEDEF_SAYFA)) & vbNewLine
                ElseIf hedefWb.ReadOnly Then
                    sorun = sorun & "- Ana dosya SALT OKUNUR acik: " & hedefWb.Name & vbNewLine
                ElseIf KilitBaskasinda(hedefWb, kilitSahip, kilitZaman) Then
                    sorun = sorun & "- Ana dosya KILITLI: " & kilitSahip & " (" & kilitZaman & ")" & vbNewLine
                ElseIf gNo = 0 Or ilkS < 2 Or sonS < ilkS Then
                    sorun = sorun & "- Gecmis kaydi okunamadi (satir " & (i + 1) & ")" & vbNewLine
                Else
                    ' Gecmis sutunu HARF olarak saklar; ana dosyaya sonradan sutun
                    ' eklenmis/silinmisse ayni harf baska sutundur.
                    kayitliAd = Trim$(GuvenliMetin(v(i, G_HEDEF_ADI)))
                    mevcutAd = Trim$(GuvenliMetin(hedefWs.Cells(1, gNo).Value))
                    yedekRef = Trim$(GuvenliMetin(v(i, G_YEDEK)))
                    If kayitliAd <> "" And BH(kayitliAd) <> BH(mevcutAd) Then
                        sorun = sorun & "- " & sutunHarf & " sutununun basligi degismis: aktarimda '" & _
                                kayitliAd & "', simdi '" & mevcutAd & "'" & vbNewLine
                    ElseIf Left$(yedekRef, 8) = "SILINDI:" Then
                        sorun = sorun & "- " & sutunHarf & " sutununun yedegi saklama politikasi geregi silinmis (" & _
                                yedekRef & "); bu aktarim artik geri alinamaz" & vbNewLine
                    ElseIf yedekRef <> "" And Not YedekVarMi(yedekRef) Then
                        sorun = sorun & "- " & sutunHarf & " sutununun yedegi (Yedek!" & yedekRef & ") bulunamadi" & vbNewLine
                    Else
                        ' PARMAK IZI: aktarimdan sonra satir eklendi/silindi mi?
                        kayitliImza = Trim$(GuvenliMetin(v(i, G_IMZA)))
                        If kayitliImza = "?" Or kayitliImza = IMZA_YOK Or kayitliImza = "" Then
                            sorun = sorun & "- Gecersiz veya eksik parmak izi: " & sutunHarf & vbNewLine
                        Else
                            If AralikImzasi(hedefWs, gNo, ilkS, sonS, (Left$(kayitliImza, 2) = "F;"), ImzaSurumu(kayitliImza)) <> kayitliImza Then
                                imzaFarki = imzaFarki & "   " & sutunHarf & " (" & GuvenliMetin(v(i, G_KAYNAK_SUTUN)) & _
                                            ") satir " & ilkS & " - " & sonS & vbNewLine
                            End If
                        End If

                        secilenSay = secilenSay + 1
                        secilen(secilenSay) = i
                        Set hedefler(secilenSay) = hedefWs
                        sutunlar(secilenSay) = gNo
                        If secilenSay <= 12 Then
                            metin = metin & "   " & sutunHarf & " (" & GuvenliMetin(v(i, G_KAYNAK_SUTUN)) & _
                                    ")  satir " & ilkS & " - " & sonS & IIf(yedekRef <> "", "  [yedekten geri yuklenir]", "") & vbNewLine
                        End If
                        If yapan = "" Then
                            yapan = Trim$(GuvenliMetin(v(i, G_KULLANICI)))
                            yapanTarih = TarihMetni(v(i, G_TARIH))
                        End If
                        Set sonHedefWb = hedefWb
                        Set sonHedefWs = hedefWs
                    End If
                End If
            End If
        End If
    Next i

    If imzaFarki <> "" Then
        sorun = sorun & "- Ana dosya aktarimdan sonra degismis (parmak izi TUTMUYOR, K29):" & vbNewLine & imzaFarki
        BellekYaz "K29_ENGEL", "Ana dosya aktarimdan sonra degismis (K29): " & TekSatir(imzaFarki)
    End If

    If sorun <> "" Then
        MsgBox "GERI ALMA YAPILMADI - hicbir hucre silinmedi" & vbNewLine & vbNewLine & _
               Sigdir(sorun, 600) & vbNewLine & _
               "Ana dosyada satir/sutun eklenmis/silinmis veya dosya degistirilmis olabilir." & vbNewLine & _
               "Devam edilseydi YANLIS hucreler temizlenebilirdi.", vbCritical, "Geri Al"
        OlayYaz "ENGEL", 0, sonParti, 0, "Geri alma durduruldu: " & TekSatir(sorun), "Hicbir sey silinmedi"
        KontrolKataloguYaz
        Exit Sub
    End If

    If secilenSay = 0 Then
        Bildir BS_BILGI, "Aktarim Paneli", "Geri alinacak kayit bulunamadi." & vbNewLine & _
               "Panelde SEC isareti koyduysan, o sutunlar son aktarimda olmayabilir."
        Exit Sub
    End If

    If secilenSay > 12 Then metin = metin & "   ... ve " & (secilenSay - 12) & " sutun daha" & vbNewLine
    baskasi = (yapan <> "" And BH(yapan) <> BH(KullaniciAdi()))
    If yapan = "" Then yapan = "(bilinmiyor - eski kayit)"

    If MsgBox("GERI ALMA ONAYI" & vbNewLine & vbNewLine & _
              "Parti      : " & sonParti & vbNewLine & _
              "Kapsam     : " & IIf(partiModu, "PARTININ TAMAMI", "SON AKTARIM") & vbNewLine & _
              "Sutunlar   : " & IIf(isaretSayisi = 0, "HEPSI", "SADECE SEC ISARETLILER") & vbNewLine & _
              "Aktarimi yapan : " & yapan & "   (" & yapanTarih & ")" & vbNewLine & _
              IIf(baskasi, "DIKKAT: Bu aktarimi BASKA bir kullanici yapti." & vbNewLine, "") & vbNewLine & _
              "Temizlenecek alanlar:" & vbNewLine & metin & vbNewLine & _
              "Bu hucreler SILINECEK (yedegi olanlar eski haline donecek)." & vbNewLine & _
              "Hedefler ve panel bekleyen degisiklikleriyle kaydedilir." & vbNewLine & _
              "Devam edilsin mi?", vbYesNo + vbExclamation + vbDefaultButton2, "Geri Al") <> vbYes Then
        Exit Sub
    End If

    ' --- 2. ASAMA: kilitle, temizle / geri yukle ---
    EkranKilitle
    On Error GoTo Hata
    Set kilitli = New Collection
    Set hedefAnahtarlari = New Sozluk
    ReDim txIds(1 To secilenSay)
    ReDim kapanan(1 To secilenSay)
    ReDim beklenenIz(1 To secilenSay)

    For t = 1 To secilenSay
        Set hedefWb = hedefler(t).Parent
        If Not hedefAnahtarlari.Exists(hedefWb.FullName) Then
            kilitNotu = KilitAl(hedefWb)
            If kilitNotu <> "" Then Err.Raise vbObjectError + 1130, , kilitNotu
            kilitli.Add hedefWb
            hedefAnahtarlari.Item(hedefWb.FullName) = True
            dogrulama = BekleyenKurtarmaNotu(hedefWb.FullName)
            If dogrulama <> "" Then Err.Raise vbObjectError + 1131, , dogrulama
        End If
        i = secilen(t)
        ilkS = GuvenliSayi(v(i, G_ILK))
        sonS = GuvenliSayi(v(i, G_SON))
        kayitliImza = Trim$(GuvenliMetin(v(i, G_IMZA)))
        If AralikImzasi(hedefler(t), sutunlar(t), ilkS, sonS, (Left$(kayitliImza, 2) = "F;"), _
                        ImzaSurumu(kayitliImza)) <> kayitliImza Then
            Err.Raise vbObjectError + 1132, , "Hedef parmak izi onaydan sonra degisti."
        End If
    Next t

    For b = 1 To kilitli.Count
        Set kilitliWb = kilitli.Item(b)
        txIds(b) = YeniGuid()
        GunlukKaydet txIds(b), kilitliWb.FullName, "ROLLBACK_IN_PROGRESS", "undo;batch=" & sonParti
    Next b
    KitabiKaliciKaydet ThisWorkbook

    HesapDurdur
    SayfaAc gec
    yazBasladi = True

    ' Ters sirada: ayni hucreye birden fazla kayit dokunduysa en son
    ' yazilan once geri alinir. Yedek ancak hedef ve Gecmis islendiginde temizlenir.
    For t = secilenSay To 1 Step -1
        i = secilen(t)
        ilkS = GuvenliSayi(v(i, G_ILK))
        sonS = GuvenliSayi(v(i, G_SON))
        yedekRef = Trim$(GuvenliMetin(v(i, G_YEDEK)))

        With hedefler(t)
            If yedekRef <> "" Then
                YedekGeriYukle yedekRef, .Range(.Cells(ilkS, sutunlar(t)), .Cells(sonS, sutunlar(t)))
                geriYuklenen = geriYuklenen + 1
            Else
                .Range(.Cells(ilkS, sutunlar(t)), .Cells(sonS, sutunlar(t))).ClearContents
            End If
        End With

        gec.Cells(i + 1, G_DURUM).Value = DURUM_GERI_ALINDI
        gec.Cells(i + 1, G_GERI_ALMA_TARIHI).Value = Now
        temizlenen = temizlenen + 1
        If enKucukIlk = 0 Or ilkS < enKucukIlk Then enKucukIlk = ilkS
        If sonS > enBuyukSon Then enBuyukSon = sonS
    Next t

    SayfaKilitle gec
    If Not sonHedefWs Is Nothing Then yeniSonSatir = SonDoluSatir(sonHedefWs)
    HesapAc
    For t = 1 To secilenSay
        i = secilen(t)
        ilkS = GuvenliSayi(v(i, G_ILK))
        sonS = GuvenliSayi(v(i, G_SON))
        beklenenIz(t) = AralikSha256(hedefler(t), sutunlar(t), ilkS, sonS, True)
        If Len(beklenenIz(t)) <> Len("F;SHA256=") + 64 Or Left$(beklenenIz(t), Len("F;SHA256=")) <> "F;SHA256=" Then
            Err.Raise vbObjectError + 1133, , "Geri alma izi hesaplanamadi."
        End If
    Next t
    For b = 1 To kilitli.Count
        Set kilitliWb = kilitli.Item(b)
        KitabiKaliciKaydet kilitliWb
        Set diskWb = DiskKopyasiniAc(kilitliWb, txIds(b), diskYol)
        For t = 1 To secilenSay
            Set hedefWb = hedefler(t).Parent
            If hedefWb Is kilitliWb Then
                i = secilen(t)
                ilkS = GuvenliSayi(v(i, G_ILK))
                sonS = GuvenliSayi(v(i, G_SON))
                Set diskWs = diskWb.Worksheets(hedefler(t).Name)
                If AralikSha256(diskWs, sutunlar(t), ilkS, sonS, True) <> beklenenIz(t) Then
                    Err.Raise vbObjectError + 1134, , "Geri alma diskteki hedef aralikta dogrulanamadi."
                End If
            End If
        Next t
        DiskKopyasiniKapat diskWb, diskYol
        Set diskWb = Nothing
        diskYol = ""
    Next b
    For k = 1 To MAX_BLOK
        OnayManifestosuSil k
    Next k
    BellekYaz "K29_ENGEL", ""

    OlayYaz "GERI ALMA", 0, sonParti, IIf(partiModu, 0, sonAktarim), _
            temizlenen & " sutun geri alindi (" & geriYuklenen & " tanesi yedekten), ana dosya satir " & _
            enKucukIlk & " - " & enBuyukSon & " (" & (enBuyukSon - enKucukIlk + 1) & " satir). Islem sonrasi son dolu satir: " & _
            yeniSonSatir & ". Aktarimi yapan: " & yapan, _
            IIf(partiModu, "Partinin tamami", "Son aktarim") & IIf(isaretSayisi = 0, ", tum sutunlar", ", SEC isaretli sutunlar"), _
            "", "", DosyaAdiGuvenli(sonHedefWb), SayfaAdiGuvenli(sonHedefWs)

    DenetimSessiz
    K29DenetimZinciriDogrula dogrulama, t, kilitNotu
    If dogrulama = "BLOCK" Or dogrulama = "ERROR" Then Err.Raise vbObjectError + 1135, , kilitNotu
    For b = 1 To kilitli.Count
        Set kilitliWb = kilitli.Item(b)
        GunlukKaydet txIds(b), kilitliWb.FullName, "ROLLED_BACK_VERIFIED", "undo;batch=" & sonParti, True
        kapanan(b) = True
    Next b
    For Each kilitliWb In kilitli
        KilitBirak kilitliWb
    Next kilitliWb
    EkranAc

    Bildir BS_OK, "Geri Al", "Geri alma tamamlandi." & vbNewLine & vbNewLine & _
           "Geri alinan sutun        : " & temizlenen & IIf(geriYuklenen > 0, "  (" & geriYuklenen & " tanesi yedekten geri yuklendi)", "") & vbNewLine & _
           "Satir araligi            : " & enKucukIlk & " - " & enBuyukSon & vbNewLine & _
           "Ana dosya : " & DosyaAdiGuvenli(sonHedefWb) & " / " & SayfaAdiGuvenli(sonHedefWs) & vbNewLine & _
           "Islem sonrasi son dolu satir : " & yeniSonSatir & vbNewLine & vbNewLine & _
           "Duzeltip tekrar aktarmak icin:" & vbNewLine & _
           "1. Eslesmeyi duzelt." & vbNewLine & _
           "2. Yazim baslangici 'Geri alinan araliga' (bosalan yere yazar)." & vbNewLine & _
           "3. Tum sutunlar icin AKTAR; yalnizca bazi sutunlar icin" & vbNewLine & _
           "   ISLEM = SEC yapip 'Secili Sutun Yamasi'." & vbNewLine & vbNewLine & _
           "Geri alma diskte dogrulandi ve denetim kaydi saklandi."
    Exit Sub

Hata:
    hataMetni = Err.Number & " - " & Err.Description
    On Error Resume Next
    DiskKopyasiniKapat diskWb, diskYol
    SayfaKilitle gec
    HesapAc
    OlayYaz "HATA", 0, sonParti, 0, "Geri alma sirasinda hata: " & hataMetni, "Gecmis'teki DURUM sutununa bak"
    If Not kilitli Is Nothing Then
        For b = 1 To kilitli.Count
            Set kilitliWb = kilitli.Item(b)
            If txIds(b) <> "" And Not kapanan(b) Then
                GunlukKaydet txIds(b), kilitliWb.FullName, _
                             IIf(yazBasladi, "UNCERTAIN_REQUIRES_RECOVERY", "FAILED_SAFE"), hataMetni, Not yazBasladi
            End If
            KilitBirak kilitliWb
        Next b
    End If
    EkranAc
    On Error GoTo 0
    MsgBox "GERI ALMA SIRASINDA HATA" & vbNewLine & vbNewLine & _
           "Hata : " & hataMetni & vbNewLine & vbNewLine & _
           IIf(yazBasladi, "Kurtarma gerekli. Ana dosyalari ve islem kanitlarini koruyun.", _
               "Hedef dosyalara yazilmadi."), vbCritical, "Hata"

End Sub


' Mutabakat/yazma hatasinda onay sormadan belirli aktarimi geri alir.
Public Function GeriAlAktarimSessiz(ByVal aktarimNo As Long, ByRef sebep As String) As Boolean

    Dim gec As Worksheet, hedefWs As Worksheet
    Dim hedefWb As Workbook
    Dim v As Variant
    Dim gecSon As Long, i As Long, gNo As Long, ilkS As Long, sonS As Long, geriSay As Long
    Dim yedekRef As String, sutunHarf As String

    GeriAlAktarimSessiz = False
    sebep = ""
    On Error GoTo Hata

    GecmisSayfasiHazirla
    Set gec = ThisWorkbook.Worksheets(SAYFA_GECMIS)
    gecSon = gec.Cells(gec.Rows.Count, G_PARTI).End(xlUp).Row
    If gecSon < 2 Then
        sebep = "Gecmis kaydi bulunamadi."
        Exit Function
    End If

    v = IkiBoyutlu(gec.Range(gec.Cells(2, 1), gec.Cells(gecSon, G_SON_SUTUN)))
    SayfaAc gec
    For i = UBound(v, 1) To 1 Step -1
        If GuvenliSayi(v(i, G_AKTARIM)) = aktarimNo And AktifMi(v(i, G_DURUM)) Then
            sutunHarf = BH(Trim$(GuvenliMetin(v(i, G_HEDEF_SUTUN))))
            gNo = SutunNo(sutunHarf)
            ilkS = GuvenliSayi(v(i, G_ILK))
            sonS = GuvenliSayi(v(i, G_SON))
            yedekRef = Trim$(GuvenliMetin(v(i, G_YEDEK)))
            Set hedefWb = DosyaBul(v(i, G_HEDEF_DOSYA))
            Set hedefWs = SayfaBul(hedefWb, v(i, G_HEDEF_SAYFA))
            If hedefWs Is Nothing Or gNo < 1 Or ilkS < 2 Or sonS < ilkS Then
                sebep = "Otomatik geri alma hedefi/araligi dogrulanamadi (aktarim " & aktarimNo & ")."
                SayfaKilitle gec
                Exit Function
            End If
            If yedekRef <> "" Then
                YedekGeriYukle yedekRef, hedefWs.Range(hedefWs.Cells(ilkS, gNo), hedefWs.Cells(sonS, gNo))
            Else
                hedefWs.Range(hedefWs.Cells(ilkS, gNo), hedefWs.Cells(sonS, gNo)).ClearContents
            End If
            gec.Cells(i + 1, G_DURUM).Value = DURUM_GERI_ALINDI
            gec.Cells(i + 1, G_GERI_ALMA_TARIHI).Value = Now
            geriSay = geriSay + 1
        End If
    Next i
    SayfaKilitle gec

    If geriSay = 0 Then
        sebep = "Aktarim " & aktarimNo & " icin geri alinacak kayit bulunamadi."
        Exit Function
    End If

    OlayYaz "GERI ALMA", 0, 0, aktarimNo, _
            "Otomatik geri alma tamamlandi (" & geriSay & " sutun).", _
            "Mutabakat/yazma hatasi nedeniyle geri alindi"
    GeriAlAktarimSessiz = True
    Exit Function

Hata:
    sebep = Err.Number & " - " & Err.Description
    On Error Resume Next
    SayfaKilitle gec

End Function


Private Function AktifMi(ByVal x As Variant) As Boolean
    AktifMi = (BH(Trim$(GuvenliMetin(x))) = DURUM_AKTIF)
End Function


Private Function GeriAlinacakMi(ByVal v As Variant, ByVal i As Long, ByVal sonParti As Long, _
                                ByVal sonAktarim As Long, ByVal partiModu As Boolean) As Boolean
    GeriAlinacakMi = False
    If Not AktifMi(v(i, G_DURUM)) Then Exit Function
    If GuvenliSayi(v(i, G_PARTI)) <> sonParti Then Exit Function
    If Not partiModu Then
        If GuvenliSayi(v(i, G_AKTARIM)) <> sonAktarim Then Exit Function
    End If
    GeriAlinacakMi = True
End Function


Private Function PartiAktarimSayisi(ByVal v As Variant, ByVal parti As Long) As Long
    Dim i As Long
    Dim gorulen As Sozluk
    Set gorulen = New Sozluk
    For i = 1 To UBound(v, 1)
        If GuvenliSayi(v(i, G_PARTI)) = parti And AktifMi(v(i, G_DURUM)) Then
            gorulen.Item(CStr(GuvenliSayi(v(i, G_AKTARIM)))) = True
        End If
    Next i
    PartiAktarimSayisi = gorulen.Count
End Function


' Kayitli imzanin hangi algoritmayla uretildigi:
'   "V;n=..."      v1.0 ozeti (adet, toplam, ilk/son)
'   "V;CRC32=..."  v1.1-dev taslagi (karakter bazli CRC32)
'   "V;C2=..."     v1.1 (tip etiketli hizli CRC32, M12_Butunluk)
Public Function ImzaSurumu(ByVal imza As String) As String
    If Mid$(imza, 3, 7) = "SHA256=" Then
        ImzaSurumu = "SHA256"
    ElseIf Mid$(imza, 3, 3) = "C2=" Then
        ImzaSurumu = "C2"
    ElseIf Mid$(imza, 3, 6) = "CRC32=" Then
        ImzaSurumu = "CRC32"
    Else
        ImzaSurumu = "n"
    End If
End Function


' ============================================================
'  PARMAK IZI
'
'  Yazilan araligin ozeti: SHA-256 (v2.0) veya eski C2/CRC32/n.
' ============================================================
Public Function AralikImzasi(ByVal ws As Worksheet, ByVal sutun As Long, ByVal ilk As Long, _
                             ByVal son As Long, ByVal formulMu As Boolean, Optional ByVal surum As String = "SHA256") As String

    Dim rng As Range
    Dim v As Variant, x As Variant
    Dim i As Long, n As Long
    Dim toplam As Double
    Dim s As String, ilkM As String, sonM As String

    On Error GoTo Hata
    If surum = "SHA256" Then
        AralikImzasi = IIf(formulMu, "F;", "V;") & "SHA256=" & AralikSha256(ws, sutun, ilk, son, formulMu)
        Exit Function
    End If

    Set rng = ws.Range(ws.Cells(ilk, sutun), ws.Cells(son, sutun))
    If formulMu Then
        v = rng.FormulaR1C1
    Else
        v = rng.Value2
    End If
    If Not IsArray(v) Then
        x = v
        ReDim v(1 To 1, 1 To 1)
        v(1, 1) = x
    End If

    If surum = "C2" Then
        AralikImzasi = IIf(formulMu, "F;", "V;") & "C2=" & HizliKarma(v)
        Exit Function
    ElseIf surum = "CRC32" Then
        AralikImzasi = IIf(formulMu, "F;", "V;") & "CRC32=" & DiziKarmasi(v)
        Exit Function
    End If

    For i = 1 To UBound(v, 1)
        x = v(i, 1)
        s = ""
        If IsError(x) Then
            s = "#E"
        ElseIf IsEmpty(x) Then
            s = ""
        ElseIf VarType(x) = vbString Then
            s = CStr(x)
        ElseIf VarType(x) = vbBoolean Then
            s = IIf(x, "D", "Y")
        ElseIf IsNumeric(x) Then
            toplam = toplam + CDbl(x)
            s = Trim$(Str$(x))
        End If
        If s <> "" Then
            n = n + 1
            If ilkM = "" Then ilkM = Left$(s, 30)
            sonM = Left$(s, 30)
        End If
    Next i

    AralikImzasi = IIf(formulMu, "F;", "V;") & "n=" & n & ";t=" & Trim$(Str$(Round(toplam, 4))) & _
                   ";i=" & ilkM & ";s=" & sonM
    Exit Function

Hata:
    AralikImzasi = "?"

End Function


' ============================================================
'  YEDEK (gizli "Yedek" sayfasi)
'
'  Uzerine yazilacak dolu hucreler (secili sutun yamasi, geri alinan
'  araliga yazim) once buraya kopyalanir. Her yedek bir sutundur:
'  1. satir anahtar "A<aktarim>|<harf>|<satir sayisi>", alti degerler.
'  Formuller "F|" + R1C1, "F|"/"V|" ile baslayan metinler "V|" +
'  metin olarak saklanir. Geri Al yedegi geri yukleyip sutunu bosaltir.
' ============================================================
Private Function YedekSayfasi() As Worksheet
    Dim ws As Worksheet
    Set ws = SayfaOlustur(SAYFA_YEDEK)
    If ws.Visible <> xlSheetVeryHidden Then ws.Visible = xlSheetVeryHidden
    Set YedekSayfasi = ws
End Function


Public Function AralikYedekle(ByVal rng As Range, ByVal aktarimNo As Long, ByVal hedefSutun As Long) As String

    Dim ws As Worksheet
    Dim col As Long, n As Long, i As Long
    Dim v As Variant, f As Variant, x As Variant
    Dim cikti() As Variant
    Dim fs As String

    Set ws = YedekSayfasi()
    n = rng.Rows.Count
    If n + 1 > ws.Rows.Count Then Err.Raise vbObjectError + 513, , "Yedek icin aralik cok buyuk"

    SayfaAc ws
    col = YedekBosSutun(ws)
    If col > ws.Columns.Count Then
        SayfaKilitle ws
        Err.Raise vbObjectError + 514, , "Yedek sayfasi dolu (16.384 sutun)"
    End If

    v = IkiBoyutlu(rng)
    If n = 1 Then
        ReDim f(1 To 1, 1 To 1)
        f(1, 1) = rng.FormulaR1C1
    Else
        f = rng.FormulaR1C1
    End If

    ReDim cikti(1 To n, 1 To 1)
    For i = 1 To n
        fs = GuvenliMetin(f(i, 1))
        x = v(i, 1)
        If Left$(fs, 1) = "=" Then
            cikti(i, 1) = "'F|" & fs
        ElseIf VarType(x) = vbString Then
            cikti(i, 1) = "'V|" & CStr(x)
        Else
            cikti(i, 1) = x
        End If
    Next i

    ws.Cells(1, col).Value = "'" & YEDEK_ONEK & aktarimNo & "|" & SutunHarfi(hedefSutun) & "|" & n
    ws.Cells(2, col).Resize(n, 1).Value = cikti
    SayfaKilitle ws
    AralikYedekle = SutunHarfi(col)

End Function


' Ilk bos yedek sutunu (saklama politikasinin bosalttigi sutunlar yeniden kullanilir)
Private Function YedekBosSutun(ByVal ws As Worksheet) As Long
    Dim son As Long, i As Long
    Dim v As Variant
    son = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If son = 1 And Trim$(GuvenliMetin(ws.Cells(1, 1).Value)) = "" Then
        YedekBosSutun = 1
        Exit Function
    End If
    v = IkiBoyutlu(ws.Range(ws.Cells(1, 1), ws.Cells(1, son)))
    For i = 1 To son
        If Trim$(GuvenliMetin(v(1, i))) = "" Then
            YedekBosSutun = i
            Exit Function
        End If
    Next i
    YedekBosSutun = son + 1
End Function


' M14: son N parti (Ayarlar: YEDEK_PARTI) disindaki partilerin yedekleri
' silinir; Gecmis'te YEDEK "SILINDI:<ref>" olur ve Rapor'a yazilir.
' Geri Al yalnizca en son etkin partiden geriye calistigi icin daha eski
' partilerin yedegine pratikte ulasilmaz; politika bunu acikca yazar.
Public Sub YedekSaklamaUygula()

    Dim gec As Worksheet, ws As Worksheet
    Dim son As Long, i As Long, enBuyuk As Long, sinir As Long, col As Long, n As Long, silinen As Long
    Dim v As Variant
    Dim ref As String

    On Error GoTo Cikis
    If Not SayfaVarMi(SAYFA_YEDEK) Or Not SayfaVarMi(SAYFA_GECMIS) Then Exit Sub
    Set gec = ThisWorkbook.Worksheets(SAYFA_GECMIS)
    Set ws = ThisWorkbook.Worksheets(SAYFA_YEDEK)
    son = gec.Cells(gec.Rows.Count, G_PARTI).End(xlUp).Row
    If son < 2 Then Exit Sub
    v = IkiBoyutlu(gec.Range(gec.Cells(2, 1), gec.Cells(son, G_SON_SUTUN)))
    For i = 1 To UBound(v, 1)
        If GuvenliSayi(v(i, G_PARTI)) > enBuyuk Then enBuyuk = GuvenliSayi(v(i, G_PARTI))
    Next i
    sinir = enBuyuk - CLng(Esik(ekYedekParti))
    If sinir < 1 Then Exit Sub
    SayfaAc ws
    SayfaAc gec
    For i = 1 To UBound(v, 1)
        ref = Trim$(GuvenliMetin(v(i, G_YEDEK)))
        If ref <> "" And Left$(ref, 8) <> "SILINDI:" And GuvenliSayi(v(i, G_PARTI)) <= sinir Then
            col = SutunNo(ref)
            If col > 0 Then
                n = GuvenliSayi(v(i, G_SATIR_SAYISI))
                If n < 1 Then n = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
                ws.Range(ws.Cells(1, col), ws.Cells(n + 1, col)).ClearContents
            End If
            gec.Cells(i + 1, G_YEDEK).Value = "SILINDI:" & ref
            silinen = silinen + 1
        End If
    Next i
    SayfaKilitle gec
    SayfaKilitle ws
    If silinen > 0 Then
        OlayYaz "YEDEK", 0, 0, 0, silinen & " sutunun yedegi saklama politikasi geregi silindi (parti <= " & sinir & _
                "; son " & CLng(Esik(ekYedekParti)) & " parti saklanir).", "Bu partiler artik geri alinamaz"
    End If
Cikis:
    On Error Resume Next
    If Not gec Is Nothing Then SayfaKilitle gec
    If Not ws Is Nothing Then SayfaKilitle ws

End Sub


Private Function YedekVarMi(ByVal ref As String) As Boolean
    Dim col As Long
    YedekVarMi = False
    If Not SayfaVarMi(SAYFA_YEDEK) Then Exit Function
    col = SutunNo(ref)
    If col < 1 Then Exit Function
    YedekVarMi = (Left$(GuvenliMetin(ThisWorkbook.Worksheets(SAYFA_YEDEK).Cells(1, col).Value), 1) = YEDEK_ONEK)
End Function


Private Sub YedekGeriYukle(ByVal ref As String, ByVal hedef As Range)

    Dim ws As Worksheet
    Dim col As Long, n As Long, i As Long
    Dim v As Variant, x As Variant
    Dim cikti() As Variant
    Dim s As String

    Set ws = YedekSayfasi()
    col = SutunNo(ref)
    n = hedef.Rows.Count
    v = SutunOku(ws, col, 2, n + 1)

    ReDim cikti(1 To n, 1 To 1)
    For i = 1 To n
        x = v(i, 1)
        If VarType(x) = vbString Then
            s = CStr(x)
            If Left$(s, 2) = "F|" Then
                cikti(i, 1) = Mid$(s, 3)
            ElseIf Left$(s, 2) = "V|" Then
                cikti(i, 1) = "'" & Mid$(s, 3)
            Else
                cikti(i, 1) = "'" & s
            End If
        ElseIf VarType(x) = vbDate Then
            cikti(i, 1) = CDbl(x)
        Else
            cikti(i, 1) = x
        End If
    Next i
    hedef.FormulaR1C1 = cikti

End Sub


Private Sub YedekTemizle(ByVal ref As String, ByVal n As Long)
    Dim ws As Worksheet
    Dim col As Long
    If ref = "" Or n < 1 Then Exit Sub
    If Not SayfaVarMi(SAYFA_YEDEK) Then Exit Sub
    col = SutunNo(ref)
    If col < 1 Then Exit Sub
    Set ws = YedekSayfasi()
    SayfaAc ws
    ws.Range(ws.Cells(1, col), ws.Cells(n + 1, col)).ClearContents
    SayfaKilitle ws
End Sub


' ============================================================
'  GECMIS
' ============================================================
Public Sub GecmisSayfasiHazirla()

    Dim gec As Worksheet
    Dim eskiAd As String
    Dim i As Long
    Dim basliklar As Variant

    Set gec = SayfaOlustur(SAYFA_GECMIS)
    SayfaAc gec

    ' Cok eski bir surumun gecmis sayfasi farkli sutun duzenindeydi
    ' (A sutunu "AKTARIM NO"). Yanlis okunmasin diye kenara alinir.
    If BH(Trim$(GuvenliMetin(gec.Range("A1").Value))) = "AKTARIM NO" Then
        eskiAd = "Gecmis_eski"
        i = 1
        Do While SayfaVarMi(eskiAd)
            i = i + 1
            eskiAd = "Gecmis_eski" & i
        Loop
        On Error Resume Next
        gec.Name = eskiAd
        On Error GoTo 0
        Set gec = SayfaOlustur(SAYFA_GECMIS)
    SayfaAc gec
    End If

    basliklar = Array("PARTI", "AKTARIM NO", "TARIH", "HEDEF DOSYA", "HEDEF SAYFA", "HEDEF SUTUN", _
                      "KAYNAK SUTUN", "ILK SATIR", "SON SATIR", "SATIR SAYISI", "DURUM", _
                      "GERI ALMA TARIHI", "HEDEF SUTUN ADI", "KULLANICI", "IMZA", "YEDEK")
    For i = 0 To UBound(basliklar)
        If Trim$(GuvenliMetin(gec.Cells(1, i + 1).Value)) = "" Then
            gec.Cells(1, i + 1).Value = basliklar(i)
            gec.Columns(i + 1).ColumnWidth = 16
        End If
    Next i
    If GuvenliMetin(gec.Cells(1, G_DURUM).Value) <> TR("DURUM") Or GuvenliMetin(gec.Cells(1, G_TARIH).Value) <> TR("TAR#IH") Then
        basliklar = Array("PART#I", "AKTARIM NO", "TAR#IH", "HEDEF DOSYA", "HEDEF SAYFA", "HEDEF S#UTUN", _
                          "KAYNAK S#UTUN", "#ILK SATIR", "SON SATIR", "SATIR SAYISI", "DURUM", _
                          "GER#I ALMA TAR#IH#I", "HEDEF S#UTUN ADI", "KULLANICI", "#IMZA", "YEDEK")
        For i = 0 To UBound(basliklar)
            gec.Cells(1, i + 1).Value = TR(CStr(basliklar(i)))
        Next i
    End If
    With gec.Range(gec.Cells(1, 1), gec.Cells(1, G_SON_SUTUN))
        .Font.Bold = True
        .Interior.Color = Palet(prTabloBaslik)
    End With
    SayfaKilitle gec

End Sub


Private Function GecmisEnBuyuk(ByVal sutun As Long) As Long

    Dim gec As Worksheet
    Dim son As Long, i As Long, enBuyuk As Long
    Dim v As Variant

    GecmisSayfasiHazirla
    Set gec = ThisWorkbook.Worksheets(SAYFA_GECMIS)
    son = gec.Cells(gec.Rows.Count, G_PARTI).End(xlUp).Row
    If son >= 2 Then
        v = SutunOku(gec, sutun, 2, son)
        For i = 1 To UBound(v, 1)
            If GuvenliSayi(v(i, 1)) > enBuyuk Then enBuyuk = GuvenliSayi(v(i, 1))
        Next i
    End If
    GecmisEnBuyuk = enBuyuk

End Function


Public Function YeniPartiNo() As Long
    YeniPartiNo = GecmisEnBuyuk(G_PARTI) + 1
End Function


Public Function YeniAktarimNo() As Long
    YeniAktarimNo = GecmisEnBuyuk(G_AKTARIM) + 1
End Function


Public Sub LogYaz(ByVal partiNo As Long, ByVal aktarimNo As Long, ByVal dosyaAdi As String, _
                  ByVal sayfaAdi As String, ByVal hedefSutunNo As Long, ByVal kaynakAdi As String, _
                  ByVal ilkSatir As Long, ByVal sonSatirDeger As Long, ByVal satirSayisi As Long, _
                  ByVal hedefSutunAdi As String, ByVal imza As String, ByVal yedekRef As String)

    Dim gec As Worksheet
    Dim yaz As Long
    Dim w(1 To 1, 1 To G_SON_SUTUN) As Variant

    Set gec = ThisWorkbook.Worksheets(SAYFA_GECMIS)
    SayfaAc gec
    yaz = gec.Cells(gec.Rows.Count, G_PARTI).End(xlUp).Row + 1

    w(1, G_PARTI) = partiNo
    w(1, G_AKTARIM) = aktarimNo
    w(1, G_TARIH) = Now
    w(1, G_HEDEF_DOSYA) = HucreMetni(dosyaAdi)
    w(1, G_HEDEF_SAYFA) = "'" & sayfaAdi
    w(1, G_HEDEF_SUTUN) = SutunHarfi(hedefSutunNo)
    w(1, G_KAYNAK_SUTUN) = HucreMetni(kaynakAdi)
    w(1, G_ILK) = ilkSatir
    w(1, G_SON) = sonSatirDeger
    w(1, G_SATIR_SAYISI) = satirSayisi
    w(1, G_DURUM) = DURUM_AKTIF
    w(1, G_HEDEF_ADI) = HucreMetni(hedefSutunAdi)
    w(1, G_KULLANICI) = HucreMetni(KullaniciAdi())
    w(1, G_IMZA) = "'" & imza
    w(1, G_YEDEK) = yedekRef
    gec.Cells(yaz, 1).Resize(1, G_SON_SUTUN).Value = w
    gec.Cells(yaz, G_TARIH).NumberFormat = "dd.mm.yyyy hh:mm"
    SayfaKilitle gec

End Sub


' Gecmiste, verilen hedef dosya/sayfa icin en son GERI ALINDI olan
' aktarimin satir araligi
Public Function GeriAlinanAralik(ByVal dosyaAdi As String, ByVal sayfaAdi As String, _
                                 ByRef ilkSatir As Long, ByRef sonSatirDeger As Long) As Boolean

    Dim gec As Worksheet
    Dim son As Long, i As Long, enSon As Long
    Dim v As Variant

    GeriAlinanAralik = False
    ilkSatir = 0
    sonSatirDeger = 0

    GecmisSayfasiHazirla
    Set gec = ThisWorkbook.Worksheets(SAYFA_GECMIS)
    son = gec.Cells(gec.Rows.Count, G_PARTI).End(xlUp).Row
    If son < 2 Then Exit Function
    v = IkiBoyutlu(gec.Range(gec.Cells(2, 1), gec.Cells(son, G_SON_SUTUN)))

    For i = 1 To UBound(v, 1)
        If BH(Trim$(GuvenliMetin(v(i, G_DURUM)))) = DURUM_GERI_ALINDI Then
            If BH(Trim$(GuvenliMetin(v(i, G_HEDEF_DOSYA)))) = BH(dosyaAdi) And _
               BH(Trim$(GuvenliMetin(v(i, G_HEDEF_SAYFA)))) = BH(sayfaAdi) Then
                If GuvenliSayi(v(i, G_AKTARIM)) > enSon Then enSon = GuvenliSayi(v(i, G_AKTARIM))
            End If
        End If
    Next i
    If enSon = 0 Then Exit Function

    For i = 1 To UBound(v, 1)
        If GuvenliSayi(v(i, G_AKTARIM)) = enSon And BH(Trim$(GuvenliMetin(v(i, G_DURUM)))) = DURUM_GERI_ALINDI Then
            If ilkSatir = 0 Or GuvenliSayi(v(i, G_ILK)) < ilkSatir Then ilkSatir = GuvenliSayi(v(i, G_ILK))
            If GuvenliSayi(v(i, G_SON)) > sonSatirDeger Then sonSatirDeger = GuvenliSayi(v(i, G_SON))
        End If
    Next i

    GeriAlinanAralik = (ilkSatir > 0 And sonSatirDeger >= ilkSatir)

End Function


' Bu kaynaktan bu hedefe yapilmis SON AKTIF aktarimin satir araligi
' (secili sutun yamasi icin). Kaynak eslesmezse hedefe yapilan son
' aktif aktarim alinir ve kaynakEslesti = False olur.
Public Function SonAktifAralik(ByVal kaynakDosya As String, ByVal kaynakSayfa As String, _
                               ByVal hedefDosya As String, ByVal hedefSayfa As String, _
                               ByRef aktarimNo As Long, ByRef ilkSatir As Long, ByRef sonSatirDeger As Long, _
                               ByRef kaynakEslesti As Boolean) As Boolean

    Dim rpr As Worksheet, gec As Worksheet
    Dim son As Long, i As Long, adayHedef As Long, adayKaynak As Long
    Dim v As Variant
    Dim aktifler As Sozluk
    Dim no As String

    SonAktifAralik = False
    aktarimNo = 0
    ilkSatir = 0
    sonSatirDeger = 0
    kaynakEslesti = False

    RaporSayfasiHazirla
    Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
    son = rpr.Cells(rpr.Rows.Count, R_TARIH).End(xlUp).Row
    If son < 2 Then Exit Function

    Set aktifler = AktifAktarimlar()
    v = IkiBoyutlu(rpr.Range(rpr.Cells(2, 1), rpr.Cells(son, R_SON)))
    For i = UBound(v, 1) To 1 Step -1
        If GuvenliMetin(v(i, R_OLAY)) = "AKTARIM" And _
           BH(Trim$(GuvenliMetin(v(i, R_HEDEF_DOSYA)))) = BH(hedefDosya) And _
           BH(Trim$(GuvenliMetin(v(i, R_HEDEF_SAYFA)))) = BH(hedefSayfa) Then
            no = Trim$(GuvenliMetin(v(i, R_AKTARIM)))
            If aktifler.Exists(no) Then
                If adayHedef = 0 Then adayHedef = GuvenliSayi(no)
                If BH(Trim$(GuvenliMetin(v(i, R_KAYNAK_DOSYA)))) = BH(kaynakDosya) And _
                   BH(Trim$(GuvenliMetin(v(i, R_KAYNAK_SAYFA)))) = BH(kaynakSayfa) Then
                    adayKaynak = GuvenliSayi(no)
                    Exit For
                End If
            End If
        End If
    Next i

    If adayKaynak > 0 Then
        aktarimNo = adayKaynak
        kaynakEslesti = True
    Else
        aktarimNo = adayHedef
    End If
    If aktarimNo = 0 Then Exit Function

    Set gec = ThisWorkbook.Worksheets(SAYFA_GECMIS)
    son = gec.Cells(gec.Rows.Count, G_PARTI).End(xlUp).Row
    v = IkiBoyutlu(gec.Range(gec.Cells(2, 1), gec.Cells(son, G_SON_SUTUN)))
    For i = 1 To UBound(v, 1)
        If GuvenliSayi(v(i, G_AKTARIM)) = aktarimNo And AktifMi(v(i, G_DURUM)) Then
            If ilkSatir = 0 Or GuvenliSayi(v(i, G_ILK)) < ilkSatir Then ilkSatir = GuvenliSayi(v(i, G_ILK))
            If GuvenliSayi(v(i, G_SON)) > sonSatirDeger Then sonSatirDeger = GuvenliSayi(v(i, G_SON))
        End If
    Next i

    SonAktifAralik = (ilkSatir >= 2 And sonSatirDeger >= ilkSatir)

End Function


' Hedef dosyaya satir eklendiginde, o noktanin ALTINDAKI butun Gecmis
' ve Rapor kayitlarinin satir numaralarini kaydirir.
Public Sub GecmisSatirlariKaydir(ByVal dosyaAdi As String, ByVal sayfaAdi As String, _
                                 ByVal esikSatir As Long, ByVal miktar As Long)

    Dim gec As Worksheet, rpr As Worksheet
    Dim son As Long, i As Long

    If miktar = 0 Then Exit Sub

    GecmisSayfasiHazirla
    Set gec = ThisWorkbook.Worksheets(SAYFA_GECMIS)
    SayfaAc gec
    son = gec.Cells(gec.Rows.Count, G_PARTI).End(xlUp).Row
    For i = 2 To son
        If BH(Trim$(GuvenliMetin(gec.Cells(i, G_HEDEF_DOSYA).Value))) = BH(dosyaAdi) And _
           BH(Trim$(GuvenliMetin(gec.Cells(i, G_HEDEF_SAYFA).Value))) = BH(sayfaAdi) Then
            If GuvenliSayi(gec.Cells(i, G_ILK).Value) >= esikSatir Then
                gec.Cells(i, G_ILK).Value = GuvenliSayi(gec.Cells(i, G_ILK).Value) + miktar
                gec.Cells(i, G_SON).Value = GuvenliSayi(gec.Cells(i, G_SON).Value) + miktar
            End If
        End If
    Next i
    SayfaKilitle gec

    RaporSayfasiHazirla
    Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
    SayfaAc rpr
    son = rpr.Cells(rpr.Rows.Count, R_TARIH).End(xlUp).Row
    For i = 2 To son
        If GuvenliMetin(rpr.Cells(i, R_OLAY).Value) = "AKTARIM" And _
           BH(Trim$(GuvenliMetin(rpr.Cells(i, R_HEDEF_DOSYA).Value))) = BH(dosyaAdi) And _
           BH(Trim$(GuvenliMetin(rpr.Cells(i, R_HEDEF_SAYFA).Value))) = BH(sayfaAdi) Then
            If GuvenliSayi(rpr.Cells(i, R_HEDEF_ILK).Value) >= esikSatir Then
                rpr.Cells(i, R_HEDEF_ILK).Value = GuvenliSayi(rpr.Cells(i, R_HEDEF_ILK).Value) + miktar
                rpr.Cells(i, R_HEDEF_SON).Value = GuvenliSayi(rpr.Cells(i, R_HEDEF_SON).Value) + miktar
            End If
        End If
    Next i
    SayfaKilitle rpr

End Sub


' Bu kaynak dosya/sayfa, bu hedefe daha once aktarilmis mi? (tamamen
' geri alinmis aktarimlar SAYILMAZ)
Public Function OncekiAktarimlar(ByVal kaynakDosya As String, ByVal kaynakSayfa As String, _
                                 ByVal hedefDosya As String, ByVal hedefSayfa As String) As String

    Dim rpr As Worksheet
    Dim son As Long, i As Long, sayac As Long
    Dim metin As String
    Dim v As Variant
    Dim aktifler As Sozluk

    RaporSayfasiHazirla
    Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
    son = rpr.Cells(rpr.Rows.Count, R_TARIH).End(xlUp).Row
    If son < 2 Then Exit Function

    Set aktifler = AktifAktarimlar()
    v = IkiBoyutlu(rpr.Range(rpr.Cells(2, 1), rpr.Cells(son, R_SON)))

    For i = UBound(v, 1) To 1 Step -1
        If GuvenliMetin(v(i, R_OLAY)) = "AKTARIM" And _
           BH(Trim$(GuvenliMetin(v(i, R_KAYNAK_DOSYA)))) = BH(kaynakDosya) And _
           BH(Trim$(GuvenliMetin(v(i, R_KAYNAK_SAYFA)))) = BH(kaynakSayfa) And _
           BH(Trim$(GuvenliMetin(v(i, R_HEDEF_DOSYA)))) = BH(hedefDosya) And _
           BH(Trim$(GuvenliMetin(v(i, R_HEDEF_SAYFA)))) = BH(hedefSayfa) Then
            If aktifler.Exists(Trim$(GuvenliMetin(v(i, R_AKTARIM)))) Then
                sayac = sayac + 1
                If sayac <= 3 Then
                    metin = metin & "   " & TarihMetni(v(i, R_TARIH)) & "   " & _
                            GuvenliMetin(v(i, R_SATIR)) & " satir   (ana dosya " & _
                            GuvenliMetin(v(i, R_HEDEF_ILK)) & " - " & GuvenliMetin(v(i, R_HEDEF_SON)) & _
                            ", " & GuvenliMetin(v(i, R_KULLANICI)) & ")" & vbNewLine
                End If
            End If
        End If
    Next i

    If sayac > 3 Then metin = metin & "   ... ve " & (sayac - 3) & " kayit daha" & vbNewLine
    OncekiAktarimlar = metin

End Function


' Gecmis'te en az bir sutunu hala AKTIF olan aktarim numaralari
Public Function AktifAktarimlar() As Sozluk

    Dim gec As Worksheet
    Dim son As Long, i As Long
    Dim v As Variant
    Dim sozluk As Sozluk

    Set sozluk = New Sozluk
    GecmisSayfasiHazirla
    Set gec = ThisWorkbook.Worksheets(SAYFA_GECMIS)
    son = gec.Cells(gec.Rows.Count, G_PARTI).End(xlUp).Row
    If son >= 2 Then
        v = IkiBoyutlu(gec.Range(gec.Cells(2, 1), gec.Cells(son, G_DURUM)))
        For i = 1 To UBound(v, 1)
            If AktifMi(v(i, G_DURUM)) Then sozluk.Item(Trim$(GuvenliMetin(v(i, G_AKTARIM)))) = True
        Next i
    End If
    Set AktifAktarimlar = sozluk

End Function


' ============================================================
'  RAPOR  (olay gunlugu)
' ============================================================
Public Sub RaporSayfasiHazirla()

    Dim rpr As Worksheet

    Set rpr = SayfaOlustur(SAYFA_RAPOR)
    SayfaAc rpr

    ' v30 duzeni (B1 = PARTI) bulunursa kayitlar yeni duzene tasinir
    If BH(Trim$(GuvenliMetin(rpr.Cells(1, 2).Value))) = "PARTI" Then
        RaporGoc rpr
        Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
        SayfaAc rpr
    End If

    If Trim$(GuvenliMetin(rpr.Cells(1, 1).Value)) = "" Then
        RaporBasligiYaz rpr
    ElseIf Trim$(GuvenliMetin(rpr.Cells(1, R_YAZILAN_TOPLAM).Value)) = "" Then
        ' v33 raporu: v34 mutabakat sutunlari eklenir
        rpr.Cells(1, R_YAZILAN_TOPLAM).Value = "HEDEFE YAZILAN TOPLAM"
        rpr.Cells(1, R_HEDEF_ONCEKI).Value = "HEDEF ONCEKI TOPLAM"
        rpr.Cells(1, R_HEDEF_YENI).Value = "HEDEF YENI TOPLAM"
        With rpr.Range(rpr.Cells(1, R_YAZILAN_TOPLAM), rpr.Cells(1, R_HEDEF_YENI))
            .Font.Bold = True
            .Interior.Color = Palet(prTabloBaslik)
            .ColumnWidth = 18
        End With
    End If

    ' v1.0: kontrol noktasi sutunu (K1..K14 + seviye), denetci filtresi icin
    If Trim$(GuvenliMetin(rpr.Cells(1, R_KONTROL).Value)) = "" Then
        rpr.Cells(1, R_KONTROL).Value = "KONTROL NOKTASI"
        With rpr.Cells(1, R_KONTROL)
            .Font.Bold = True
            .Interior.Color = Palet(prTabloBaslik)
            .ColumnWidth = 16
        End With
    End If

    ' v1.1: kaynak soyu, izler, sure, adet, kalite, metrikler
    If Trim$(GuvenliMetin(rpr.Cells(1, R_KAYNAK_YOL).Value)) = "" Then
        RaporV11Basliklari rpr
    End If
    ' SY-04: gorunen basliklar Turkce (ic sutun numaralari degismez)
    If GuvenliMetin(rpr.Cells(1, R_ACIKLAMA).Value) <> TR("A#CIKLAMA") Then RaporBasliklariTR rpr
    SayfaKilitle rpr

End Sub


Private Sub RaporBasliklariTR(ByVal rpr As Worksheet)
    Dim basliklar As Variant
    Dim i As Long
    basliklar = Array("TAR#IH", "KULLANICI", "OLAY", "PANEL", "PART#I", "AKTARIM NO", "A#CIKLAMA", "KARAR / SONU#C", _
                      "KAYNAK DOSYA", "KAYNAK SAYFA", "HEDEF DOSYA", "HEDEF SAYFA", "KAYNAK SON SATIR", _
                      "AKTARILAN SATIR", "S#UTUN SAYISI", "HEDEF #ILK SATIR", "HEDEF SON SATIR", "F#ILTRE", _
                      "SAB#IT DE#GER", "TUTAR MUTABAKATI", "AYLIK DOSYA TOPLAMI", "TUTAR HEDEF S#UTUN", _
                      "EXCEL KULLANICI ADI", "HEDEFE YAZILAN TOPLAM", "HEDEF #ONCEK#I TOPLAM", "HEDEF YEN#I TOPLAM", _
                      "KONTROL NOKTASI", "KAYNAK YOL", "KAYNAK BOYUT (bayt)", "KAYNAK DE#G#I#ST#IR#ILME", _
                      "KAYNAK KARMA", "#I#CER#IK #IZ#I", "S#URE (ms)", "ADET MUTABAKATI", "KAL#ITE", "METR#IKLER")
    For i = 0 To UBound(basliklar)
        rpr.Cells(1, i + 1).Value = TR(CStr(basliklar(i)))
    Next i
    rpr.Cells(1, R_TARIH).NumberFormat = "@"
    With rpr.Range(rpr.Cells(1, 1), rpr.Cells(1, R_SON))
        .Font.Bold = True
        .Interior.Color = Palet(prTabloBaslik)
    End With
End Sub


Private Sub RaporV11Basliklari(ByVal rpr As Worksheet)
    Dim basliklar As Variant
    Dim i As Long
    basliklar = Array("KAYNAK YOL", "KAYNAK BOYUT", "KAYNAK DEGISTIRILME", "KAYNAK KARMA", "ICERIK IZI", _
                      "SURE (ms)", "ADET MUTABAKATI", "KALITE", "METRIKLER")
    For i = 0 To UBound(basliklar)
        rpr.Cells(1, R_KAYNAK_YOL + i).Value = basliklar(i)
    Next i
    With rpr.Range(rpr.Cells(1, R_KAYNAK_YOL), rpr.Cells(1, R_SON))
        .Font.Bold = True
        .Interior.Color = Palet(prTabloBaslik)
        .ColumnWidth = 16
    End With
    rpr.Columns(R_KAYNAK_YOL).ColumnWidth = 40
    rpr.Columns(R_ADET).ColumnWidth = 30
    rpr.Columns(R_METRIK).ColumnWidth = 60
End Sub


Private Sub RaporBasligiYaz(ByVal rpr As Worksheet)

    Dim basliklar As Variant
    Dim i As Long

    basliklar = Array("TARIH", "KULLANICI", "OLAY", "PANEL", "PARTI", "AKTARIM NO", _
                      "ACIKLAMA", "KARAR / SONUC", "KAYNAK DOSYA", "KAYNAK SAYFA", _
                      "HEDEF DOSYA", "HEDEF SAYFA", "KAYNAK SON SATIR", "AKTARILAN SATIR", _
                      "SUTUN SAYISI", "HEDEF ILK SATIR", "HEDEF SON SATIR", "FILTRE", _
                      "SABIT DEGER", "TUTAR MUTABAKATI", "AYLIK DOSYA TOPLAMI", _
                      "TUTAR HEDEF SUTUN", "EXCEL KULLANICI ADI", "HEDEFE YAZILAN TOPLAM", _
                      "HEDEF ONCEKI TOPLAM", "HEDEF YENI TOPLAM", "KONTROL NOKTASI")
    For i = 0 To UBound(basliklar)
        rpr.Cells(1, i + 1).Value = basliklar(i)
    Next i

    With rpr.Range(rpr.Cells(1, 1), rpr.Cells(1, R_SON))
        .Font.Bold = True
        .Interior.Color = Palet(prTabloBaslik)
        .VerticalAlignment = xlCenter
    End With

    rpr.Columns(R_TARIH).ColumnWidth = 17
    rpr.Columns(R_TARIH).NumberFormat = "dd.mm.yyyy hh:mm"
    rpr.Cells(1, R_TARIH).NumberFormat = "@"
    rpr.Columns(R_KULLANICI).ColumnWidth = 14
    rpr.Columns(R_OLAY).ColumnWidth = 14
    rpr.Columns(R_PANEL).ColumnWidth = 7
    rpr.Columns(R_PARTI).ColumnWidth = 7
    rpr.Columns(R_AKTARIM).ColumnWidth = 10
    rpr.Columns(R_ACIKLAMA).ColumnWidth = 70
    rpr.Columns(R_ACIKLAMA).WrapText = True
    rpr.Columns(R_KARAR).ColumnWidth = 28
    rpr.Columns(R_KARAR).WrapText = True
    rpr.Range(rpr.Columns(R_KAYNAK_DOSYA), rpr.Columns(R_SON)).ColumnWidth = 16
    rpr.Columns(R_MUTABAKAT).ColumnWidth = 40
    rpr.Columns(R_FILTRE).ColumnWidth = 30
    RaporV11Basliklari rpr
    rpr.Rows(1).WrapText = False

End Sub


' v30 Rapor sayfasini (her satir bir aktarim, 19 sutun) olay gunlugu
' duzenine tasir. Once yeni sayfa tam yazilir, eski ancak sonra silinir.
Private Sub RaporGoc(ByVal eski As Worksheet)

    Dim yeni As Worksheet
    Dim son As Long, i As Long, n As Long
    Dim v As Variant, w() As Variant

    On Error GoTo Hata

    son = eski.Cells(eski.Rows.Count, 1).End(xlUp).Row
    Application.DisplayAlerts = False
    If SayfaVarMi("Rapor_gecis") Then ThisWorkbook.Worksheets("Rapor_gecis").Delete
    Set yeni = ThisWorkbook.Worksheets.Add(After:=eski)
    yeni.Name = "Rapor_gecis"
    RaporBasligiYaz yeni

    If son >= 2 Then
        n = son - 1
        v = IkiBoyutlu(eski.Range(eski.Cells(2, 1), eski.Cells(son, 19)))
        ReDim w(1 To n, 1 To R_SON)
        For i = 1 To n
            w(i, R_TARIH) = v(i, 1)
            w(i, R_KULLANICI) = v(i, 17)
            w(i, R_OLAY) = "AKTARIM"
            w(i, R_PANEL) = v(i, 4)
            w(i, R_PARTI) = v(i, 2)
            w(i, R_AKTARIM) = v(i, 3)
            w(i, R_ACIKLAMA) = GuvenliMetin(v(i, 10)) & " satir, " & GuvenliMetin(v(i, 11)) & _
                               " sutun -> ana dosya satir " & GuvenliMetin(v(i, 12)) & " - " & _
                               GuvenliMetin(v(i, 13)) & "   (v30 kaydindan tasindi)"
            w(i, R_KARAR) = HucreMetni(GuvenliMetin(v(i, 16)))
            w(i, R_KAYNAK_DOSYA) = v(i, 5)
            w(i, R_KAYNAK_SAYFA) = v(i, 6)
            w(i, R_HEDEF_DOSYA) = v(i, 7)
            w(i, R_HEDEF_SAYFA) = v(i, 8)
            w(i, R_KAYNAK_SON) = v(i, 9)
            w(i, R_SATIR) = v(i, 10)
            w(i, R_SUTUN) = v(i, 11)
            w(i, R_HEDEF_ILK) = v(i, 12)
            w(i, R_HEDEF_SON) = v(i, 13)
            w(i, R_FILTRE) = HucreMetni(GuvenliMetin(v(i, 14)))
            w(i, R_SABIT) = v(i, 15)
            w(i, R_MUTABAKAT) = HucreMetni(GuvenliMetin(v(i, 16)))
            w(i, R_AYLIK_TOPLAM) = v(i, 18)
            w(i, R_TUTAR_SUTUN) = v(i, 19)
            w(i, R_EXCEL_KULLANICI) = v(i, 17)
        Next i
        yeni.Range(yeni.Cells(2, 1), yeni.Cells(son, R_SON)).Value = w
        yeni.Range(yeni.Cells(2, R_OLAY), yeni.Cells(son, R_OLAY)).Interior.Color = OlayRengi("AKTARIM")
    End If

    eski.Delete
    yeni.Name = SAYFA_RAPOR
    Application.DisplayAlerts = True
    Exit Sub

Hata:
    Application.DisplayAlerts = True
    MsgBox "RAPOR SAYFASI YENI DUZENE TASINAMADI" & vbNewLine & vbNewLine & _
           "Hata : " & Err.Number & " - " & Err.Description & vbNewLine & vbNewLine & _
           "Eski Rapor sayfasi silinmedi. 'Rapor_gecis' adinda yarim" & vbNewLine & _
           "bir sayfa kalmis olabilir; onu silip tekrar dene.", vbCritical, "Rapor"

End Sub


Public Function OlayRengi(ByVal olay As String) As Long
    Select Case olay
        Case "AKTARIM":                         OlayRengi = Palet(prOkZemin)
        Case "DIKKAT", "UYARI", "SATIR EKLEME": OlayRengi = Palet(prDikkatZemin)
        Case "ENGEL", "HATA":                   OlayRengi = Palet(prEngelZemin)
        Case "GERI ALMA":                       OlayRengi = Palet(prMarkaZemin)
        Case "KONTROL", "MUTABAKAT":            OlayRengi = Palet(prOneriZemin)
        Case "IPTAL":                           OlayRengi = Palet(prYuzey)
        Case Else:                              OlayRengi = Palet(prZemin)
    End Select
End Function


' Rapor sayfasina bir olay satiri yazar, satir numarasini dondurur.
' Kayit yazilamasa bile asil islemi DURDURMAZ (kendi hata yakalayicisi var).
Public Function OlayYaz(ByVal olay As String, ByVal panelNo As Long, _
                        ByVal parti As Long, ByVal aktarim As Long, _
                        ByVal aciklama As String, ByVal karar As String, _
                        Optional ByVal kaynakDosya As String = "", _
                        Optional ByVal kaynakSayfa As String = "", _
                        Optional ByVal hedefDosya As String = "", _
                        Optional ByVal hedefSayfa As String = "", _
                        Optional ByVal kontrol As String = "") As Long

    Dim rpr As Worksheet
    Dim yaz As Long
    Dim zaman As Date
    Dim oncekiHash As String, yeniHash As String

    OlayYaz = 0
    On Error GoTo Cikis

    RaporSayfasiHazirla
    Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
    SayfaAc rpr
    yaz = rpr.Cells(rpr.Rows.Count, R_TARIH).End(xlUp).Row + 1
    zaman = Now

    oncekiHash = BellekOku("AUDIT_HEAD")
    If oncekiHash = "" Then oncekiHash = String$(64, "0")
    yeniHash = Sha256Utf8(oncekiHash & "|" & Format$(zaman, "yyyy-mm-dd hh:nn:ss") & "|" & olay & "|" & _
                          panelNo & "|" & parti & "|" & aktarim & "|" & Left$(aciklama, 500) & "|" & Left$(karar, 500))

    rpr.Cells(yaz, R_TARIH).Value = zaman
    rpr.Cells(yaz, R_KULLANICI).Value = HucreMetni(KullaniciAdi())
    rpr.Cells(yaz, R_OLAY).Value = olay
    rpr.Cells(yaz, R_OLAY).Interior.Color = OlayRengi(olay)
    If panelNo > 0 Then rpr.Cells(yaz, R_PANEL).Value = panelNo
    If parti > 0 Then rpr.Cells(yaz, R_PARTI).Value = parti
    If aktarim > 0 Then rpr.Cells(yaz, R_AKTARIM).Value = aktarim
    ' Excel consumes the first apostrophe as the text prefix. Always supply
    ' this prefix so the stored text matches the text hashed above.
    If aciklama <> "" Then rpr.Cells(yaz, R_ACIKLAMA).Value2 = "'" & Left$(aciklama, 30000)
    If karar <> "" Then rpr.Cells(yaz, R_KARAR).Value2 = "'" & Left$(karar, 30000)
    If kaynakDosya <> "" Then rpr.Cells(yaz, R_KAYNAK_DOSYA).Value = HucreMetni(kaynakDosya)
    If kaynakSayfa <> "" Then rpr.Cells(yaz, R_KAYNAK_SAYFA).Value = "'" & kaynakSayfa
    If hedefDosya <> "" Then rpr.Cells(yaz, R_HEDEF_DOSYA).Value = HucreMetni(hedefDosya)
    If hedefSayfa <> "" Then rpr.Cells(yaz, R_HEDEF_SAYFA).Value = "'" & hedefSayfa
    rpr.Cells(yaz, R_EXCEL_KULLANICI).Value = HucreMetni(Application.UserName)
    If kontrol <> "" Then
        rpr.Cells(yaz, R_KONTROL).Value = kontrol
        If InStr(kontrol, KD_ENGEL) > 0 Then
            rpr.Cells(yaz, R_KONTROL).Interior.Color = Palet(prDurumHata)
        Else
            rpr.Cells(yaz, R_KONTROL).Interior.Color = Palet(prDurumUyari)
        End If
    End If
    rpr.Cells(yaz, R_METRIK).Value = "'hash=" & yeniHash & ";prev=" & Left$(oncekiHash, 16)
    SayfaKilitle rpr
    BellekYaz "AUDIT_HEAD", yeniHash

    OlayYaz = yaz
    Exit Function

Cikis:
    On Error Resume Next
    If Not rpr Is Nothing Then SayfaKilitle rpr

End Function


' v1.1 ek alanlari (soy, izler, sure, adet, kalite, metrikler)
Public Sub RaporEkAlanlar(ByVal satir As Long, ByVal yol As String, ByVal boyut As Double, ByVal zaman As String, _
                          ByVal karma As String, ByVal icerik As String, ByVal sureMs As Double, _
                          ByVal adet As String, ByVal kalite As Double, ByVal metrik As String)
    Dim rpr As Worksheet
    Dim mevcutMetrik As String
    If satir < 2 Then Exit Sub
    On Error Resume Next
    Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
    SayfaAc rpr
    If yol <> "" Then rpr.Cells(satir, R_KAYNAK_YOL).Value = HucreMetni(yol)
    If boyut > 0 Then rpr.Cells(satir, R_KAYNAK_BOYUT).Value = boyut
    If zaman <> "" Then rpr.Cells(satir, R_KAYNAK_ZAMAN).Value = "'" & zaman
    If karma <> "" Then rpr.Cells(satir, R_KAYNAK_KARMA).Value = "'" & karma
    If icerik <> "" Then rpr.Cells(satir, R_ICERIK_IZI).Value = "'" & icerik
    If sureMs > 0 Then rpr.Cells(satir, R_SURE_MS).Value = sureMs
    If adet <> "" Then
        rpr.Cells(satir, R_ADET).Value = HucreMetni(adet)
        If Left$(adet, 7) = "TUTUYOR" Then
            rpr.Cells(satir, R_ADET).Interior.Color = Palet(prOkZemin)
        ElseIf Left$(adet, 8) = "FARK VAR" Then
            rpr.Cells(satir, R_ADET).Interior.Color = Palet(prEngelZemin)
        End If
    End If
    If kalite >= 0 Then rpr.Cells(satir, R_KALITE).Value = kalite
    If metrik <> "" Then
        mevcutMetrik = GuvenliMetin(rpr.Cells(satir, R_METRIK).Value)
        If Left$(mevcutMetrik, 5) = "hash=" Then
            rpr.Cells(satir, R_METRIK).Value = "'" & mevcutMetrik & ";" & metrik
        Else
            rpr.Cells(satir, R_METRIK).Value = "'" & metrik
        End If
    End If
    SayfaKilitle rpr
    On Error GoTo 0
End Sub


' Ayni ana dosya sayfasina ayni icerik iziyle yapilmis ETKIN aktarimlar
Public Function IcerikIziBul(ByVal hedefDosya As String, ByVal hedefSayfa As String, ByVal izi As String) As String

    Dim rpr As Worksheet
    Dim son As Long, i As Long, sayac As Long
    Dim v As Variant
    Dim aktifler As Sozluk

    If izi = "" Then Exit Function
    RaporSayfasiHazirla
    Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
    son = rpr.Cells(rpr.Rows.Count, R_TARIH).End(xlUp).Row
    If son < 2 Then Exit Function
    Set aktifler = AktifAktarimlar()
    v = IkiBoyutlu(rpr.Range(rpr.Cells(2, 1), rpr.Cells(son, R_SON)))
    For i = UBound(v, 1) To 1 Step -1
        If GuvenliMetin(v(i, R_OLAY)) = "AKTARIM" And GuvenliMetin(v(i, R_ICERIK_IZI)) = izi And _
           BH(Trim$(GuvenliMetin(v(i, R_HEDEF_DOSYA)))) = BH(hedefDosya) And _
           BH(Trim$(GuvenliMetin(v(i, R_HEDEF_SAYFA)))) = BH(hedefSayfa) Then
            If aktifler.Exists(Trim$(GuvenliMetin(v(i, R_AKTARIM)))) Then
                sayac = sayac + 1
                If sayac <= 3 Then
                    IcerikIziBul = IcerikIziBul & TarihMetni(v(i, R_TARIH)) & "  aktarim " & GuvenliMetin(v(i, R_AKTARIM)) & _
                                   " (" & GuvenliMetin(v(i, R_KAYNAK_DOSYA)) & " / " & GuvenliMetin(v(i, R_KAYNAK_SAYFA)) & "); "
                End If
            End If
        End If
    Next i

End Function


' K11: ayni hedef + ayni panelden ETKIN aktarimlarin son 12 takvim ayi
' (icinde bulunulan ay haric). Dizi 1 = gecen ay ... 12 = 12 ay once.
Public Sub AylikGecmis(ByVal hedefDosya As String, ByVal hedefSayfa As String, ByVal panelNo As Long, _
                       ByVal bugun As Date, aylikN() As Double, aylikT() As Double, _
                       ayVar() As Boolean, tutarVar() As Boolean)

    Dim rpr As Worksheet
    Dim son As Long, i As Long, ay As Long
    Dim v As Variant
    Dim aktifler As Sozluk
    Dim buAy As Date

    ReDim aylikN(1 To 12)
    ReDim aylikT(1 To 12)
    ReDim ayVar(1 To 12)
    ReDim tutarVar(1 To 12)
    RaporSayfasiHazirla
    Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
    son = rpr.Cells(rpr.Rows.Count, R_TARIH).End(xlUp).Row
    If son < 2 Then Exit Sub
    Set aktifler = AktifAktarimlar()
    buAy = DateSerial(Year(bugun), Month(bugun), 1)
    v = IkiBoyutlu(rpr.Range(rpr.Cells(2, 1), rpr.Cells(son, R_SON)))
    For i = 1 To UBound(v, 1)
        If GuvenliMetin(v(i, R_OLAY)) = "AKTARIM" And IsDate(v(i, R_TARIH)) Then
            If GuvenliSayi(v(i, R_PANEL)) = panelNo And _
               BH(Trim$(GuvenliMetin(v(i, R_HEDEF_DOSYA)))) = BH(hedefDosya) And _
               BH(Trim$(GuvenliMetin(v(i, R_HEDEF_SAYFA)))) = BH(hedefSayfa) Then
                If aktifler.Exists(Trim$(GuvenliMetin(v(i, R_AKTARIM)))) Then
                    ay = DateDiff("m", CDate(v(i, R_TARIH)), buAy)
                    If ay >= 1 And ay <= 12 Then
                        ayVar(ay) = True
                        aylikN(ay) = aylikN(ay) + GuvenliSayi(v(i, R_SATIR))
                        If IsNumeric(v(i, R_AYLIK_TOPLAM)) And Trim$(GuvenliMetin(v(i, R_AYLIK_TOPLAM))) <> "" Then
                            tutarVar(ay) = True
                            aylikT(ay) = aylikT(ay) + CDbl(v(i, R_AYLIK_TOPLAM))
                        End If
                    End If
                End If
            End If
        End If
    Next i

End Sub


' Basarili bir aktarimi Rapor'a AKTARIM olayi olarak yazar
Public Function RaporYaz(ByVal partiNo As Long, ByVal aktarimNo As Long, ByVal k As Long, _
                    ByVal kaynakDosya As String, ByVal kaynakSayfa As String, _
                    ByVal hedefDosya As String, ByVal hedefSayfa As String, _
                    ByVal kaynakSonSatir As Long, ByVal aktarilanSatir As Long, _
                    ByVal sutunSayisi As Long, ByVal hedefIlk As Long, ByVal hedefSon As Long, _
                    ByVal filtre As String, ByVal sabit As String, ByVal mutabakat As String, _
                    ByVal tutarVar As Boolean, ByVal kaynakToplam As Double, ByVal tutarHedefHarf As String, _
                    ByVal yazilanToplam As Double, ByVal hedefOnceki As Double, ByVal hedefYeni As Double) As Long

    Dim rpr As Worksheet
    Dim yaz As Long

    yaz = OlayYaz("AKTARIM", k, partiNo, aktarimNo, _
                  SayiMetni(aktarilanSatir) & " satir, " & sutunSayisi & _
                  " sutun  ->  ana dosya satir " & SayiMetni(hedefIlk) & " - " & SayiMetni(hedefSon), _
                  mutabakat, kaynakDosya, kaynakSayfa, hedefDosya, hedefSayfa)
    RaporYaz = yaz
    If yaz = 0 Then Exit Function

    On Error Resume Next
    Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
    SayfaAc rpr
    rpr.Cells(yaz, R_KAYNAK_SON).Value = kaynakSonSatir
    rpr.Cells(yaz, R_SATIR).Value = aktarilanSatir
    rpr.Cells(yaz, R_SUTUN).Value = sutunSayisi
    rpr.Cells(yaz, R_HEDEF_ILK).Value = hedefIlk
    rpr.Cells(yaz, R_HEDEF_SON).Value = hedefSon
    rpr.Cells(yaz, R_FILTRE).Value = HucreMetni(Trim$(filtre))
    rpr.Cells(yaz, R_SABIT).Value = HucreMetni(sabit)
    rpr.Cells(yaz, R_MUTABAKAT).Value = HucreMetni(mutabakat)
    If Left$(mutabakat, 7) = "TUTUYOR" Then
        rpr.Cells(yaz, R_MUTABAKAT).Interior.Color = Palet(prDurumHazir)
    ElseIf Left$(mutabakat, 8) = "FARK VAR" Then
        rpr.Cells(yaz, R_MUTABAKAT).Interior.Color = Palet(prDurumHata)
        rpr.Cells(yaz, R_MUTABAKAT).Font.Bold = True
    End If
    If tutarVar Then
        rpr.Cells(yaz, R_AYLIK_TOPLAM).Value = kaynakToplam
        rpr.Cells(yaz, R_TUTAR_SUTUN).Value = tutarHedefHarf
        rpr.Cells(yaz, R_YAZILAN_TOPLAM).Value = yazilanToplam
        rpr.Cells(yaz, R_HEDEF_ONCEKI).Value = hedefOnceki
        rpr.Cells(yaz, R_HEDEF_YENI).Value = hedefYeni
    End If
    SayfaKilitle rpr
    On Error GoTo 0

End Function


' ============================================================
'  TUTAR MUTABAKATI (son aktif PARTI, simdiki hal)
'
'  Son aktif partideki (ayni AKTAR turu) HER aktarim icin Rapor'da
'  saklanan "aylik dosyada aktarilan toplam" ile ana dosyada o satir
'  araliginin SIMDIKI toplami karsilastirilir ve tek tabloda gosterilir.
'  Bulundugun panelin satiri ">>" ile isaretlenir. Aktarimdan sonra
'  elle yapilan degisiklikleri de yakalar.
' ============================================================
Public Sub TutarMutabakatiSon()

    Dim rpr As Worksheet, hedefWs As Worksheet
    Dim son As Long, i As Long, n As Long, aktifPanel As Long, panelNo As Long
    Dim parti As Long, sonParti As Long, ilkSatir As Long, sonSatirDeger As Long, hedefSutunNo As Long
    Dim hedefDosya As String, hedefSayfa As String, hedefSutunHarf As String
    Dim kaynakToplam As Double, simdikiToplam As Double, fark As Double
    Dim aktifler As Sozluk, gorulen As Sozluk
    Dim v As Variant
    Dim aktarimVar As Boolean, tutarliVar As Boolean, hepsiTutuyor As Boolean
    Dim tablo As String, satir As String, durum As String, no As String

    RaporSayfasiHazirla
    Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
    son = rpr.Cells(rpr.Rows.Count, R_TARIH).End(xlUp).Row
    If son < 2 Then
        Bildir BS_BILGI, "Aktarim Paneli", "Rapor kaydi yok; once bir aktarim yapilmali."
        Exit Sub
    End If

    Set aktifler = AktifAktarimlar()
    v = IkiBoyutlu(rpr.Range(rpr.Cells(2, 1), rpr.Cells(son, R_SON)))

    ' --- Tutari kayitli ETKIN aktarimlarin en son partisi ---
    For i = UBound(v, 1) To 1 Step -1
        If GuvenliMetin(v(i, R_OLAY)) = "AKTARIM" Then
            aktarimVar = True
            If IsNumeric(v(i, R_AYLIK_TOPLAM)) And Trim$(GuvenliMetin(v(i, R_AYLIK_TOPLAM))) <> "" Then
                tutarliVar = True
                If aktifler.Exists(Trim$(GuvenliMetin(v(i, R_AKTARIM)))) Then
                    parti = GuvenliSayi(v(i, R_PARTI))
                    If parti > sonParti Then sonParti = parti
                End If
            End If
        End If
    Next i

    If sonParti = 0 Then
        If Not aktarimVar Then
            Bildir BS_BILGI, "Tutar Mutabakati", "Henuz hic aktarim yapilmamis."
        ElseIf Not tutarliVar Then
            Bildir BS_DIKKAT, "Tutar Mutabakati", "Son aktarimlarda tutar sutunu secilmemis." & vbNewLine & _
                   "Panelde 'Tutar sutunu (mutabakat)' secip aktarim yaparsan" & vbNewLine & _
                   "bu kontrol calisir."
        Else
            Bildir BS_BILGI, "Tutar Mutabakati", "Kontrol edilecek ETKIN bir aktarim yok (hepsi geri alinmis)."
        End If
        Exit Sub
    End If

    aktifPanel = AktifBlok()
    hepsiTutuyor = True
    Set gorulen = New Sozluk

    ' --- Partideki her aktarim (Rapor sirasiyla) ---
    For i = 1 To UBound(v, 1)
        no = Trim$(GuvenliMetin(v(i, R_AKTARIM)))
        If GuvenliMetin(v(i, R_OLAY)) = "AKTARIM" And GuvenliSayi(v(i, R_PARTI)) = sonParti And _
           aktifler.Exists(no) And Not gorulen.Exists(no) Then
            gorulen.Item(no) = True
            panelNo = GuvenliSayi(v(i, R_PANEL))
            satir = IIf(panelNo = aktifPanel, ">> ", "   ") & "PANEL " & panelNo & "  (aktarim " & no & ")  "

            If IsNumeric(v(i, R_AYLIK_TOPLAM)) And Trim$(GuvenliMetin(v(i, R_AYLIK_TOPLAM))) <> "" Then
                hedefDosya = GuvenliMetin(v(i, R_HEDEF_DOSYA))
                hedefSayfa = GuvenliMetin(v(i, R_HEDEF_SAYFA))
                ilkSatir = GuvenliSayi(v(i, R_HEDEF_ILK))
                sonSatirDeger = GuvenliSayi(v(i, R_HEDEF_SON))
                hedefSutunHarf = GuvenliMetin(v(i, R_TUTAR_SUTUN))
                hedefSutunNo = SutunNo(hedefSutunHarf)
                kaynakToplam = CDbl(v(i, R_AYLIK_TOPLAM))
                Set hedefWs = SayfaBul(DosyaBul(hedefDosya), hedefSayfa)

                If hedefWs Is Nothing Then
                    durum = "ANA DOSYA ACIK DEGIL"
                    hepsiTutuyor = False
                    satir = satir & hedefDosya & ": " & durum
                ElseIf hedefSutunNo = 0 Or ilkSatir < 2 Then
                    durum = "KAYIT OKUNAMADI"
                    hepsiTutuyor = False
                    satir = satir & durum
                Else
                    Dim tolDec As Variant, decSimdi As Variant, decKaynak As Variant, decFark As Variant
                    tolDec = CDec(Esik(ekMutabakatTolerans))
                    On Error GoTo TutarOkumaHatasi
                    decSimdi = AralikToplamiDec(hedefWs, hedefSutunNo, ilkSatir, sonSatirDeger)
                    On Error GoTo 0
                    simdikiToplam = CDbl(decSimdi)
                    decKaynak = CDec(kaynakToplam)
                    decFark = decKaynak - decSimdi
                    fark = CDbl(decFark)
                    If Abs(decFark) < tolDec Then
                        durum = "TUTUYOR"
                    Else
                        durum = "FARK VAR"
                        hepsiTutuyor = False
                    End If
                    satir = satir & hedefSutunHarf & " " & ilkSatir & "-" & sonSatirDeger & ":  aylik " & _
                            TutarMetni(kaynakToplam) & "  simdi " & TutarMetni(simdikiToplam) & _
                            "  fark " & TutarMetni(fark) & "  " & durum
                    GoTo KayitYazildi
TutarOkumaHatasi:
                    On Error GoTo 0
                    durum = "HATA (" & Err.Description & ")"
                    hepsiTutuyor = False
                    satir = satir & durum
KayitYazildi:
                End If
                OlayYaz "MUTABAKAT", panelNo, sonParti, GuvenliSayi(no), _
                        "Tutar kontrolu: aylik " & TutarMetni(kaynakToplam) & ", ana dosyada simdi " & _
                        TutarMetni(simdikiToplam) & " (sutun " & hedefSutunHarf & ", satir " & ilkSatir & "-" & sonSatirDeger & ")", _
                        durum, "", "", hedefDosya, hedefSayfa
            Else
                satir = satir & "tutar sutunu secilmemisti"
            End If
            tablo = tablo & satir & vbNewLine
            n = n + 1
        End If
    Next i

    MsgBox "SON PARTI (" & sonParti & ", " & n & " aktarim)  -  " & _
           IIf(hepsiTutuyor, "TUTARI TUTUYOR", "FARK VAR") & vbNewLine & vbNewLine & _
           Sigdir(tablo, 750) & vbNewLine & _
           IIf(hepsiTutuyor, "Butun aktarimlarda FARK = 0,00.", _
               "Fark olan satirlarda aktarimdan sonra degisiklik yapilmis ya da" & vbNewLine & _
               "ustlerine satir eklenip silinmis olabilir; kontrol et.") & vbNewLine & _
           "(>> : bulundugun panel)", IIf(hepsiTutuyor, vbInformation, vbExclamation), "Tutar Mutabakati"

End Sub
