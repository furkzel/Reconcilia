Attribute VB_Name = "M18_Mutabakat"
Option Explicit
Option Private Module

Private Type GunlukUtcSaat
    Yil As Integer
    Ay As Integer
    HaftaninGunu As Integer
    Gun As Integer
    Saat As Integer
    Dakika As Integer
    Saniye As Integer
    Milisaniye As Integer
End Type

Private Declare PtrSafe Function CopyFileDiskten Lib "kernel32" Alias "CopyFileW" ( _
    ByVal kaynak As LongPtr, ByVal hedef As LongPtr, ByVal varsaDurdur As Long) As Long
Private Declare PtrSafe Sub GunlukUtcOku Lib "kernel32" Alias "GetSystemTime" (ByRef zaman As GunlukUtcSaat)

' ============================================================
' RECONCILIA v2.0  -  M18_Mutabakat
' Exact Decimal reconciliation, K24 record-level verification,
' K30 post-commit persistence verification, ApprovalManifest,
' and durable pre-write recovery journal.
' ============================================================

' Exact Decimal sum over a single column range.
' Returns 0 on success, >0 count of invalid/error/date/boolean cells.
Public Function AralikSayisalDec(ByVal ws As Worksheet, ByVal sutun As Long, ByVal ilk As Long, ByVal son As Long, _
                                 ByRef toplam As Variant, ByRef bos As Long) As Long
    Dim v As Variant, x As Variant
    Dim i As Long, hataSay As Long
    Dim d As Double
    Dim decVal As Variant

    toplam = CDec(0)
    bos = 0
    hataSay = 0
    If son < ilk Then
        AralikSayisalDec = 0
        Exit Function
    End If

    v = ws.Range(ws.Cells(ilk, sutun), ws.Cells(son, sutun)).Value2
    If Not IsArray(v) Then
        x = v
        ReDim v(1 To 1, 1 To 1)
        v(1, 1) = x
    End If

    For i = 1 To UBound(v, 1)
        x = v(i, 1)
        If IsError(x) Or VarType(x) = vbBoolean Or VarType(x) = vbDate Then
            hataSay = hataSay + 1
        ElseIf IsEmpty(x) Then
            bos = bos + 1
        ElseIf VarType(x) = vbString Then
            If Trim$(CStr(x)) = "" Then
                bos = bos + 1
            ElseIf MetinSayisi(CStr(x), d) Then
                On Error GoTo TasimHatasi
                decVal = CDec(d)
                toplam = toplam + decVal
                On Error GoTo 0
            Else
                hataSay = hataSay + 1
            End If
        ElseIf SayiDegeri(x, d) Then
            On Error GoTo TasimHatasi
            If VarType(x) = vbDecimal Or VarType(x) = vbCurrency Then
                toplam = toplam + CDec(x)
            Else
                toplam = toplam + CDec(d)
            End If
            On Error GoTo 0
        Else
            hataSay = hataSay + 1
        End If
    Next i
    AralikSayisalDec = hataSay
    Exit Function

TasimHatasi:
    On Error GoTo 0
    AralikSayisalDec = hataSay + 1
End Function


Public Function AralikToplamiDec(ByVal ws As Worksheet, ByVal sutun As Long, ByVal ilk As Long, ByVal son As Long) As Variant
    Dim toplam As Variant, bos As Long, hataSay As Long
    hataSay = AralikSayisalDec(ws, sutun, ilk, son, toplam, bos)
    If hataSay > 0 Then
        Err.Raise vbObjectError + 1102, "AralikToplamiDec", _
                  "Hedef mutabakat sutununda " & hataSay & " adet hatali/gecersiz hucre var."
    End If
    AralikToplamiDec = toplam
End Function


' K24: compute R2-CELL-v1 SHA-256 across mapped columns on target worksheet
Public Function HedefKayitIzi(ByVal ws As Worksheet, ByRef hedefNo() As Long, ByVal gercekAdet As Long, _
                                ByVal ilkS As Long, ByVal sonS As Long, ByRef formulMu() As Boolean) As String
    Dim cols() As Variant
    Dim fArr() As Variant
    Dim colArr As Variant
    Dim j As Long, i As Long, n As Long
    Dim satirlar() As String
    Dim hucreler() As String
    Dim rng As Range

    On Error GoTo Hata
    n = sonS - ilkS + 1
    If n <= 0 Or gercekAdet <= 0 Then
        HedefKayitIzi = ""
        Exit Function
    End If

    ReDim cols(1 To gercekAdet)
    For j = 1 To gercekAdet
        Set rng = ws.Range(ws.Cells(ilkS, hedefNo(j)), ws.Cells(sonS, hedefNo(j)))
        If formulMu(j) Then
            If rng.Cells.Count = 1 Then
                ReDim fArr(1 To 1, 1 To 1)
                fArr(1, 1) = rng.FormulaR1C1
                cols(j) = fArr
            Else
                cols(j) = rng.FormulaR1C1
            End If
        Else
            cols(j) = IkiBoyutlu(rng)
        End If
    Next j

    ReDim satirlar(1 To n)
    ReDim hucreler(1 To gercekAdet)
    For i = 1 To n
        For j = 1 To gercekAdet
            colArr = cols(j)
            hucreler(j) = HucreKodlaR2(colArr(i, 1), formulMu(j))
        Next j
        satirlar(i) = Join(hucreler, "|")
    Next i
    HedefKayitIzi = Sha256Utf8(Join(satirlar, vbLf))
    Exit Function
Hata:
    HedefKayitIzi = "?"
End Function


Public Sub OnayManifestosuYaz(ByVal k As Long, ByVal planIzi As String, ByVal kaynakIzi As String, _
                              ByVal hedefOnIzi As String, ByVal politikaIzi As String, _
                              Optional ByVal anahtarOnek As String = "MAN|")
    Dim mHash As String
    Dim payload As String
    payload = planIzi & "|" & kaynakIzi & "|" & hedefOnIzi & "|" & politikaIzi
    mHash = Sha256Utf8(payload)
    BellekYaz anahtarOnek & k, mHash & vbTab & planIzi & vbTab & kaynakIzi & vbTab & hedefOnIzi & vbTab & _
              politikaIzi & vbTab & Format$(Now, "yyyy-mm-dd hh:nn:ss")
End Sub


Public Function OnayManifestosuDogrula(ByVal k As Long, ByVal planIzi As String, ByVal kaynakIzi As String, _
                                        ByVal hedefOnIzi As String, ByVal politikaIzi As String, _
                                        ByRef sebep As String, Optional ByVal anahtarOnek As String = "MAN|", _
                                        Optional ByVal hedefDegistiIzinli As Boolean = False) As Boolean
    Dim ham As String
    Dim parca() As String
    Dim beklenen As String
    Dim onayZaman As Date

    OnayManifestosuDogrula = False
    ham = BellekOku(anahtarOnek & k)
    If ham = "" Then
        sebep = "On Kontrol manifestosu bulunamadi. Aktarimdan once '3 On Kontrol' calistirilmalidir (K16)."
        Exit Function
    End If
    parca = Split(ham, vbTab)
    If UBound(parca) < 5 Then
        sebep = "Onay manifestosu bozuk. On Kontrol'u yeniden calistirin."
        Exit Function
    End If
    beklenen = Sha256Utf8(planIzi & "|" & kaynakIzi & "|" & hedefOnIzi & "|" & politikaIzi)
    If parca(0) <> beklenen Then
        If parca(1) <> planIzi Then
            sebep = "Eslesme plani veya hedef/politika On Kontrol'den sonra degisti (K14/K16)."
            Exit Function
        ElseIf parca(2) <> kaynakIzi Then
            sebep = "Kaynak veri On Kontrol'den sonra degisti (K14)."
            Exit Function
        ElseIf parca(4) <> politikaIzi Then
            sebep = "Esik/politika degerleri On Kontrol'den sonra degisti (K28)."
            Exit Function
        ElseIf Not hedefDegistiIzinli Then
            sebep = "Hedef dosya durumu On Kontrol'den sonra degisti (K14)."
            Exit Function
        End If
    End If

    On Error Resume Next
    onayZaman = CDate(parca(5))
    On Error GoTo 0
    If onayZaman > 0 Then
        If (Now - onayZaman) * 24 > 12 Then
            sebep = "On Kontrol manifestosunun suresi doldu (>12 saat). Yeniden On Kontrol calistirin."
            Exit Function
        End If
    End If
    OnayManifestosuDogrula = True
End Function


Public Sub OnayManifestosuSil(ByVal k As Long, Optional ByVal anahtarOnek As String = "")
    If anahtarOnek = "" Then
        BellekYaz "MAN|" & k, ""
        BellekYaz "MAN_SEC|" & k, ""
    Else
        BellekYaz anahtarOnek & k, ""
    End If
End Sub


Public Sub KitabiKaliciKaydet(ByVal wb As Workbook)
    If wb.ReadOnly Or wb.Path = "" Then Err.Raise vbObjectError + 1121, , "Workbook is read-only or unsaved."
    If Not wb Is ThisWorkbook Then KilitDurumunuDogrula wb, True
    wb.Save
    If Not wb Is ThisWorkbook Then KilitDurumunuDogrula wb, False
    If Not wb.Saved Then Err.Raise vbObjectError + 1122, , "Excel did not complete the workbook save."
End Sub


' The open workbook is a memory view. Verify a new read-only view of the
' bytes Excel actually saved, with macros and external link updates disabled.
Public Function DiskKopyasiniAc(ByVal wb As Workbook, ByVal txId As String, ByRef kopya As String) As Workbook
    Dim aday As String, guvenlik As Long, hata As String
    Dim nokta As Long

    nokta = InStrRev(wb.Name, ".")
    If nokta = 0 Then Err.Raise vbObjectError + 1123, , "Workbook extension could not be verified."
    aday = GunlukKlasoru(wb.FullName) & "\verify-" & txId & Mid$(wb.Name, nokta)
    If CopyFileDiskten(StrPtr(wb.FullName), StrPtr(aday), 1) = 0 Then
        Err.Raise vbObjectError + 1124, , "Saved workbook could not be read back."
    End If
    kopya = aday
    guvenlik = Application.AutomationSecurity
    On Error GoTo Hata
    Application.AutomationSecurity = 3    ' msoAutomationSecurityForceDisable
    Set DiskKopyasiniAc = Application.Workbooks.Open(kopya, UpdateLinks:=0, ReadOnly:=True, _
                                IgnoreReadOnlyRecommended:=True, AddToMru:=False, CorruptLoad:=xlNormalLoad)
    Application.AutomationSecurity = guvenlik
    Exit Function
Hata:
    hata = Err.Description
    Application.AutomationSecurity = guvenlik
    Err.Raise vbObjectError + 1125, , "Saved workbook could not be opened for verification: " & hata
End Function


Public Sub DiskKopyasiniKapat(ByVal gorunum As Workbook, ByVal kopya As String)
    If Not gorunum Is Nothing Then gorunum.Close SaveChanges:=False
    If kopya <> "" Then Kill kopya
End Sub


' A target marker survives an Excel crash even if Bellek was never saved.
' Keep it until the target, panel audit and terminal sidecar are all durable.
Public Sub GunlukKaydet(ByVal txId As String, ByVal hedefYol As String, ByVal durum As String, _
                        ByVal detay As String, Optional ByVal paneliKaydet As Boolean = False)
    Dim zaman As String
    Dim aktifYol As String, kilitliDurum As Boolean

    hedefYol = DosyaKimlikYolu(hedefYol)
    If hedefYol = "" Then Err.Raise vbObjectError + 1130, , "Hedef yolu dogrulanamadi."
    zaman = GunlukUtcMetni()
    aktifYol = GunlukAktifYolu(hedefYol)
    kilitliDurum = (durum = "COMMITTING" Or durum = "ROLLBACK_IN_PROGRESS" Or durum = "UNCERTAIN_REQUIRES_RECOVERY")
    If kilitliDurum Then GunlukDosyasiYaz aktifYol, txId & vbTab & durum & vbTab & zaman
    BellekYaz "TX|" & txId, durum & vbTab & hedefYol & vbTab & zaman & vbTab & detay
    If kilitliDurum Then
        BellekYaz "TX_ACTIVE|" & BH(hedefYol), txId & vbTab & durum & vbTab & zaman
    ElseIf durum = "COMMITTED_VERIFIED" Or durum = "ROLLED_BACK_VERIFIED" Or durum = "FAILED_SAFE" Then
        BellekYaz "TX_ACTIVE|" & BH(hedefYol), ""
    End If
    If paneliKaydet Then KitabiKaliciKaydet ThisWorkbook
    GunlukDosyasiYaz GunlukKlasoru(hedefYol) & "\" & txId & ".json", _
        "{""schema_version"":1,""tx_id"":""" & txId & """,""state"":""" & durum & """,""updated_at"":""" & zaman & _
        """,""detail"":""" & GunlukJsonMetni(detay) & """}"
    If paneliKaydet Or durum = "FAILED_SAFE" Then
        If Dir$(aktifYol) <> "" Then Kill aktifYol
    End If
End Sub


Private Function GunlukUtcMetni() As String
    Dim zaman As GunlukUtcSaat
    GunlukUtcOku zaman
    GunlukUtcMetni = Format$(DateSerial(zaman.Yil, zaman.Ay, zaman.Gun), "yyyy-mm-dd") & "T" & _
                     Format$(TimeSerial(zaman.Saat, zaman.Dakika, zaman.Saniye), "hh:nn:ss") & "Z"
End Function


Public Function BekleyenKurtarmaNotu(ByVal hedefYol As String) As String
    Dim v As String
    If hedefYol = "" Or InStr(hedefYol, "://") > 0 Then Exit Function
    On Error GoTo Hata
    hedefYol = DosyaKimlikYolu(hedefYol)
    If hedefYol = "" Then GoTo Hata
    v = BellekOku("TX_ACTIVE|" & BH(hedefYol))
    If v <> "" Then
        BekleyenKurtarmaNotu = v
    ElseIf Dir$(GunlukAktifYolu(hedefYol)) <> "" Then
        BekleyenKurtarmaNotu = "Diskte bekleyen kurtarma kaydi var. Recovery incelemesi gerekli."
    End If
    Exit Function
Hata:
    BekleyenKurtarmaNotu = "Diskteki kurtarma kaydi denetlenemedi."
End Function


Private Function GunlukKlasoru(ByVal hedefYol As String) As String
    If DosyaKimlikYolu(hedefYol) = "" Then Err.Raise vbObjectError + 1130, , "Hedef yolu dogrulanamadi."
    If Not YerelPanelUygun() Then Err.Raise vbObjectError + 1131, , "Yerel panel gerekli."
    If Left$(DosyaKimlikYolu(hedefYol), 2) = "\\" Then hedefYol = ThisWorkbook.FullName
    GunlukKlasoru = Left$(hedefYol, InStrRev(hedefYol, "\")) & ".reconcilia-journal"
End Function


Private Function GunlukAktifYolu(ByVal hedefYol As String) As String
    GunlukAktifYolu = GunlukKlasoru(hedefYol) & "\" & Sha256Utf8(LCase$(hedefYol)) & ".active"
End Function


Private Sub GunlukDosyasiYaz(ByVal dosya As String, ByVal metin As String)
    Dim klasor As String, hata As String
    Dim f As Integer
    On Error GoTo Hata
    klasor = Left$(dosya, InStrRev(dosya, "\") - 1)
    If Dir(klasor, 16) = "" Then MkDir klasor
    f = FreeFile
    Open dosya For Output Lock Read Write As #f
    Print #f, metin
    Close #f
    Exit Sub
Hata:
    hata = Err.Description
    On Error Resume Next
    If f > 0 Then Close #f
    On Error GoTo 0
    Err.Raise vbObjectError + 1126, , "Transaction journal could not be saved: " & hata
End Sub


Private Function GunlukJsonMetni(ByVal metin As String) As String
    Dim i As Long, harf As String, kod As Long
    For i = 1 To Len(metin)
        harf = Mid$(metin, i, 1)
        kod = AscW(harf) And &HFFFF&
        Select Case kod
            Case 34, 92: GunlukJsonMetni = GunlukJsonMetni & "\" & harf
            Case 32 To 126: GunlukJsonMetni = GunlukJsonMetni & harf
            Case Else: GunlukJsonMetni = GunlukJsonMetni & "\u" & Right$("0000" & Hex$(kod), 4)
        End Select
    Next i
End Function
