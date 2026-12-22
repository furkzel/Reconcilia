Attribute VB_Name = "M17_KontrolMotoru"
Option Explicit
Option Private Module

' ============================================================
' RECONCILIA v2.0  -  M17_KontrolMotoru
' Hardened K01-K30 validation checks, formula injection/link
' defense (K21), policy bounds (K28), capacity (K27), and
' separated quality vs coverage scoring.
' ============================================================

Public Function K21MetinTetikleyiciMi(ByVal s As String) As Boolean
    Dim i As Long, L As Long, ch As Long, c As String
    K21MetinTetikleyiciMi = False
    L = Len(s)
    i = 1
    Do While i <= L
        ch = AscW(Mid$(s, i, 1))
        If ch < 0 Then ch = ch + 65536
        ' Skip ASCII whitespace (space, tab, LF, VT, FF, CR), NBSP (160), ZWSP (8203), BOM (65279)
        If ch = 32 Or (ch >= 9 And ch <= 13) Or ch = 160 Or ch = 8203 Or ch = 65279 Then
            i = i + 1
        Else
            Exit Do
        End If
    Loop
    If i > L Then Exit Function
    c = Mid$(s, i, 1)
    If c = "=" Or c = "+" Or c = "-" Or c = "@" Then K21MetinTetikleyiciMi = True
End Function


Public Function K21TehlikeliFormulMu(ByVal formul As String) As Boolean
    Dim b As String, inner As String, prevCh As String
    Dim posOpen As Long, posClose As Long

    b = BH(Trim$(formul))
    If b = "" Then Exit Function
    If Left$(b, 1) <> "=" Then Exit Function
    If InStr(b, "CMD|") > 0 Or InStr(b, "EXEC|") > 0 Or InStr(b, "POWERSHELL|") > 0 Then
        K21TehlikeliFormulMu = True: Exit Function
    End If
    If InStr(b, "WEBSERVICE(") > 0 Or InStr(b, "FILTERXML(") > 0 Or InStr(b, "HYPERLINK(") > 0 Or InStr(b, "RTD(") > 0 Then
        K21TehlikeliFormulMu = True: Exit Function
    End If
    posOpen = InStr(b, "[")
    Do While posOpen > 0
        posClose = InStr(posOpen + 1, b, "]")
        If posClose > posOpen Then
            inner = Mid$(b, posOpen + 1, posClose - posOpen - 1)
            prevCh = ""
            If posOpen > 1 Then prevCh = Mid$(b, posOpen - 1, 1)
            If Not ((prevCh = "R" Or prevCh = "C") And Len(inner) > 0 And Not (inner Like "*[!0-9-]*") And IsNumeric(inner)) Then
                K21TehlikeliFormulMu = True: Exit Function
            End If
            posOpen = InStr(posClose + 1, b, "[")
        Else
            Exit Do
        End If
    Loop
End Function


Public Function K26DepolamaUygunMu(ByVal wb As Workbook, ByRef sebep As String) As Boolean
    K26DepolamaUygunMu = False
    If wb Is Nothing Then
        sebep = "Hedef calisma kitabi bulunamadi."
        Exit Function
    End If
    If wb.Path = "" Then
        sebep = "Hedef calisma kitabi henuz kaydedilmemis (K26). Once kaydedin."
        Exit Function
    End If
    If InStr(wb.FullName, "://") > 0 Then
        sebep = "Bulut URL (https://) uzerindeki kitaplarda atomik kilit desteklenmez; aktarim engellendi (K26)."
        Exit Function
    End If
    If wb.ReadOnly Then
        sebep = "Hedef dosya salt okunur acilmis; yazma engellendi (K26)."
        Exit Function
    End If
    If KilitYolunuDogrula(wb) = "" Then
        sebep = "K26: Yerel panel, hedef yolu, SMB protokolu veya kilit durumu dogrulanamadi."
        Exit Function
    End If
    sebep = IIf(Left$(DosyaKimlikYolu(wb.FullName), 2) = "\\", "smb_unc", "local_ntfs")
    K26DepolamaUygunMu = True
End Function


Public Function K27KapasiteUygunMu(ByVal sonSatir As Long, ByVal eklenecek As Long, ByRef sebep As String) As Boolean
    If sonSatir + eklenecek > 1048576 Then
        sebep = "Excel satir siniri asiliyor (" & (sonSatir + eklenecek) & " > 1.048.576) (K27)."
        K27KapasiteUygunMu = False
    Else
        K27KapasiteUygunMu = True
    End If
End Function


Public Function K28PolitikaSinirKontrol(ByRef sebep As String) As Boolean
    Dim tol As Double, kilitDk As Double, yedekP As Double
    Dim bosMu As Boolean, sayisalMi As Boolean

    If Not EsikHamKontrol(ekMutabakatTolerans, tol, bosMu, sayisalMi) Then
        sebep = "K7_TOLERANS gecersiz sayisal deger (K28)."
        K28PolitikaSinirKontrol = False
        Exit Function
    End If
    If Not bosMu And (tol < 0 Or tol > 0.01) Then
        sebep = "K7_TOLERANS sinir disi ([0, 0.01]): " & tol & " (K28)."
        K28PolitikaSinirKontrol = False
        Exit Function
    End If

    If Not EsikHamKontrol(ekKilitDakika, kilitDk, bosMu, sayisalMi) Then
        sebep = "KILIT_DAKIKA gecersiz sayisal deger (K28)."
        K28PolitikaSinirKontrol = False
        Exit Function
    End If
    If Not bosMu And kilitDk < 1 Then
        sebep = "KILIT_DAKIKA en az 1 dakika olmalidir (K28)."
        K28PolitikaSinirKontrol = False
        Exit Function
    End If

    If Not EsikHamKontrol(ekYedekParti, yedekP, bosMu, sayisalMi) Then
        sebep = "YEDEK_PARTI gecersiz sayisal deger (K28)."
        K28PolitikaSinirKontrol = False
        Exit Function
    End If
    If Not bosMu And yedekP < 1 Then
        sebep = "YEDEK_PARTI en az 1 olmalidir (K28)."
        K28PolitikaSinirKontrol = False
        Exit Function
    End If

    K28PolitikaSinirKontrol = True
End Function


Public Function PolitikaOzetiIzi() As String
    PolitikaOzetiIzi = Sha256Utf8( _
        Trim$(Str$(Esik(ekMutabakatTolerans))) & "|" & _
        Trim$(Str$(Esik(ekK9KopyaEngel))) & "|" & _
        Trim$(Str$(Esik(ekKilitDakika))) & "|" & _
        Trim$(Str$(Esik(ekTarihAltYil))) & "|" & _
        Trim$(Str$(Esik(ekTarihUstAy))) & "|" & _
        Trim$(Str$(Esik(ekBuyukHasar))) & "|" & _
        Trim$(Str$(Esik(ekBenfordMad))))
End Function


' Returns separated quality score (0-100 or -1) and control coverage pct (0-100)
Public Sub KaliteVeKapsamHesapla(ByRef kDurum() As String, ByVal mTamlik As Double, ByVal mGecerlilik As Double, _
                                  ByVal mTekillik As Double, ByVal mMakulluk As Double, ByVal mMutabakat As Double, _
                                  ByRef outKalite As Double, ByRef outKapsam As Double)
    Dim pay As Double, payda As Double
    Dim i As Long, uygulanabilir As Long, olculen As Long

    pay = 0: payda = 0
    If mTamlik >= 0 Then pay = pay + KS_TAMLIK * mTamlik: payda = payda + KS_TAMLIK
    If mGecerlilik >= 0 Then pay = pay + KS_GECERLILIK * mGecerlilik: payda = payda + KS_GECERLILIK
    If mTekillik >= 0 Then pay = pay + KS_TEKILLIK * mTekillik: payda = payda + KS_TEKILLIK
    If mMakulluk >= 0 Then pay = pay + KS_MAKULLUK * mMakulluk: payda = payda + KS_MAKULLUK
    If mMutabakat >= 0 Then pay = pay + KS_MUTABAKAT * mMutabakat: payda = payda + KS_MUTABAKAT

    If payda > 0 Then
        outKalite = Round(pay / payda * 100, 1)
    Else
        outKalite = -1
    End If

    uygulanabilir = 0
    olculen = 0
    For i = 1 To K_SAYI
        If kDurum(i) <> KD_YOK Then
            uygulanabilir = uygulanabilir + 1
            If kDurum(i) = KD_OK Or kDurum(i) = KD_DIKKAT Or kDurum(i) = KD_ENGEL Then
                olculen = olculen + 1
            End If
        End If
    Next i
    If uygulanabilir > 0 Then
        outKapsam = Round(olculen / uygulanabilir * 100, 1)
    Else
        outKapsam = 0
    End If
End Sub


Private Function KontrolTemizMetin(ByVal s As String) As String
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbNewLine, " | ")
    s = Replace(s, vbLf, " | ")
    s = Replace(s, vbCr, " ")
    KontrolTemizMetin = Left$(Trim$(s), 600)
End Function


Public Sub KontrolSonuclariSifirla(ByVal k As Long, Optional ByVal sebep As String = "")
    Dim i As Long, k1 As Long, k2 As Long, n As Long
    Dim onceki(1 To MAX_BLOK) As Boolean
    Dim anahtarlar() As String, degerler() As String
    Dim zamanDamga As String

    If k <= 0 Then
        k1 = 1
        k2 = MAX_BLOK
    Else
        k1 = k
        k2 = k
    End If

    If sebep <> "" Then
        For i = k1 To k2
            If BellekOku("KRUN|" & i) <> "" Or BellekOku("KSTALE|" & i) <> "" Then onceki(i) = True
        Next i
    End If

    If k <= 0 Then
        BellekOnekTemizle "KRES|"
        BellekOnekTemizle "KRUN|"
    Else
        BellekOnekTemizle "KRES|" & k & "|"
        BellekYaz "KRUN|" & k, ""
    End If

    If sebep <> "" Then
        zamanDamga = KontrolTemizMetin(sebep) & vbTab & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        ReDim anahtarlar(1 To k2 - k1 + 1)
        ReDim degerler(1 To k2 - k1 + 1)
        n = 0
        For i = k1 To k2
            If onceki(i) Then
                n = n + 1
                anahtarlar(n) = "KSTALE|" & i
                degerler(n) = zamanDamga
            End If
        Next i
        If n > 0 Then BellekCokluYaz anahtarlar, degerler, n
    ElseIf k <= 0 Then
        BellekOnekTemizle "KSTALE|"
    Else
        BellekYaz "KSTALE|" & k, ""
    End If
End Sub


Public Sub KontrolCalismaBaslat(ByVal k As Long, ByVal runId As String, ByVal faz As String, _
                                Optional ByVal txId As String = "")
    BellekOnekTemizle "KRES|" & k & "|"
    BellekYaz "KSTALE|" & k, ""
    BellekYaz "KRUN|" & k, runId & vbTab & faz & vbTab & txId & vbTab & Format$(Now, "yyyy-mm-dd hh:nn:ss")
End Sub


Public Sub KontrolSonucYaz(ByVal k As Long, ByVal kod As String, ByVal faz As String, ByVal durum As String, _
                           ByVal bulguSay As Long, ByVal kanit As String, Optional ByVal txId As String = "", _
                           Optional ByVal runId As String = "")
    Dim payload As String
    payload = durum & vbTab & faz & vbTab & CStr(bulguSay) & vbTab & KontrolTemizMetin(kanit) & vbTab & _
              txId & vbTab & runId & vbTab & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    BellekYaz "KRES|" & k & "|" & kod, payload
End Sub


Public Function KontrolSonucOku(ByVal k As Long, ByVal kod As String, ByRef durum As String, ByRef faz As String, _
                                ByRef bulguSay As Long, ByRef kanit As String, ByRef txId As String, _
                                ByRef runId As String, ByRef zaman As String) As Boolean
    Dim ham As String
    Dim parcalar() As String

    KontrolSonucOku = False
    durum = "": faz = "": bulguSay = 0: kanit = "": txId = "": runId = "": zaman = ""
    ham = BellekOku("KRES|" & k & "|" & kod)
    If ham = "" Then Exit Function
    parcalar = Split(ham, vbTab)
    If UBound(parcalar) < 3 Then Exit Function
    durum = Trim$(parcalar(0))
    If durum = "" Then Exit Function
    faz = parcalar(1)
    bulguSay = CLng(Val(parcalar(2)))
    kanit = parcalar(3)
    If UBound(parcalar) >= 4 Then txId = parcalar(4)
    If UBound(parcalar) >= 5 Then runId = parcalar(5)
    If UBound(parcalar) >= 6 Then zaman = parcalar(6)
    KontrolSonucOku = True
End Function


Public Function K18ParaBirimiUygunMu(ByRef kol As Variant, ByRef uygun() As Long, ByVal n As Long, _
                                     ByRef durum As String, ByRef bulguSay As Long, ByRef kanit As String, _
                                     Optional ByRef paraBirimi As String = "") As Boolean
    Dim i As Long, c As Long, dolu As Long, gecersiz As Long, cLen As Long, ch As Long
    Dim kodOk As Boolean
    Dim s As String, ilkKod As String, farkliListe As String, bozukListe As String
    Dim benzersiz As Sozluk

    K18ParaBirimiUygunMu = True
    bulguSay = 0
    kanit = ""
    paraBirimi = ""
    If n <= 0 Then
        durum = "NOT_APPLICABLE"
        kanit = "Satir yok"
        Exit Function
    End If

    Set benzersiz = New Sozluk
    For i = 1 To n
        s = BH(Trim$(GuvenliMetin(kol(uygun(i), 1))))
        If s <> "" Then
            dolu = dolu + 1
            cLen = Len(s)
            kodOk = (cLen = 3)
            If kodOk Then
                For c = 1 To 3
                    ch = AscW(Mid$(s, c, 1))
                    If ch < 65 Or ch > 90 Then
                        kodOk = False
                        Exit For
                    End If
                Next c
            End If
            If Not kodOk Then
                gecersiz = gecersiz + 1
                If gecersiz <= 3 Then bozukListe = bozukListe & s & " "
            Else
                If ilkKod = "" Then ilkKod = s
                If Not benzersiz.Exists(s) Then
                    benzersiz.Item(s) = True
                    farkliListe = farkliListe & s & ", "
                End If
            End If
        End If
    Next i

    If dolu = 0 Then
        durum = "NOT_APPLICABLE"
        kanit = "Para birimi sutunu tamamen bos"
        Exit Function
    End If

    If gecersiz > 0 Or benzersiz.Count > 1 Then
        K18ParaBirimiUygunMu = False
        durum = "BLOCK"
        bulguSay = gecersiz + IIf(benzersiz.Count > 1, benzersiz.Count - 1, 0)
        If gecersiz > 0 Then kanit = "Gecersiz ISO-4217 (" & gecersiz & "): " & Trim$(bozukListe) & "; "
        If benzersiz.Count > 1 Then kanit = kanit & "Karisik para birimleri: " & Left$(farkliListe, Len(farkliListe) - 2)
    Else
        durum = "PASS"
        paraBirimi = ilkKod
        kanit = "Tek gecerli para birimi: " & ilkKod & " (" & dolu & " satir)"
    End If
End Function


Public Sub K29DenetimZinciriDogrula(ByRef durum As String, ByRef bulguSay As Long, ByRef kanit As String)
    Dim rpr As Worksheet
    Dim son As Long, i As Long, kirik As Long
    Dim v As Variant
    Dim oncekiHash As String, kayitHash As String, hesaplanan As String, auditHead As String
    Dim metrik As String, onceki16 As String, ilkKirikNot As String
    Dim zamanStr As String

    bulguSay = 0
    auditHead = BellekOku("AUDIT_HEAD")

    If Not SayfaVarMi(SAYFA_RAPOR) Then
        If auditHead <> "" Then
            durum = "BLOCK": bulguSay = 1: kanit = "Rapor sayfasi eksik ancak AUDIT_HEAD mevcut"
        Else
            durum = "NOT_RUN": kanit = "Henuz denetim olayi yok"
        End If
        Exit Sub
    End If

    Set rpr = ThisWorkbook.Worksheets(SAYFA_RAPOR)
    son = rpr.Cells(rpr.Rows.Count, R_TARIH).End(xlUp).Row
    If son < 2 Then
        If auditHead <> "" Then
            durum = "BLOCK": bulguSay = 1: kanit = "Rapor bos ancak AUDIT_HEAD mevcut (kayit silinmis)"
        Else
            durum = "NOT_RUN": kanit = "Henuz denetim olayi yok"
        End If
        Exit Sub
    End If

    v = IkiBoyutlu(rpr.Range(rpr.Cells(2, 1), rpr.Cells(son, R_SON)))
    oncekiHash = String$(64, "0")
    For i = 1 To UBound(v, 1)
        metrik = GuvenliMetin(v(i, R_METRIK))
        If Left$(metrik, 5) <> "hash=" Or Len(metrik) < 89 Then
            kirik = kirik + 1
            If ilkKirikNot = "" Then ilkKirikNot = "satir " & (i + 1) & " hash bicimi bozuk"
        Else
            kayitHash = Mid$(metrik, 6, 64)
            onceki16 = ""
            If Mid$(metrik, 70, 6) = ";prev=" Then onceki16 = Mid$(metrik, 76, 16)
            If IsDate(v(i, R_TARIH)) Then
                zamanStr = Format$(CDate(v(i, R_TARIH)), "yyyy-mm-dd hh:nn:ss")
            Else
                zamanStr = ""
            End If
            hesaplanan = Sha256Utf8(oncekiHash & "|" & zamanStr & "|" & GuvenliMetin(v(i, R_OLAY)) & "|" & _
                                    CLng(Val(GuvenliMetin(v(i, R_PANEL)))) & "|" & _
                                    CLng(Val(GuvenliMetin(v(i, R_PARTI)))) & "|" & _
                                    CLng(Val(GuvenliMetin(v(i, R_AKTARIM)))) & "|" & _
                                    Left$(GuvenliMetin(v(i, R_ACIKLAMA)), 500) & "|" & _
                                    Left$(GuvenliMetin(v(i, R_KARAR)), 500))
            If onceki16 <> Left$(oncekiHash, 16) Or kayitHash <> hesaplanan Then
                kirik = kirik + 1
                If ilkKirikNot = "" Then ilkKirikNot = "satir " & (i + 1) & " denetim zinciri uyusmuyor"
                oncekiHash = kayitHash
            Else
                oncekiHash = hesaplanan
            End If
        End If
    Next i

    If auditHead <> "" And oncekiHash <> auditHead Then
        kirik = kirik + 1
        If ilkKirikNot = "" Then ilkKirikNot = "Rapor son hash != AUDIT_HEAD"
    End If

    If kirik > 0 Then
        durum = "BLOCK"
        bulguSay = kirik
        kanit = "Denetim zinciri bozulmus (" & ilkKirikNot & ")"
    Else
        durum = "PASS"
        bulguSay = 0
        kanit = (son - 1) & " denetim olayi dogrulandi; head=" & Left$(oncekiHash, 12)
    End If
End Sub
