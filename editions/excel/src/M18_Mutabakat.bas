Attribute VB_Name = "M18_Mutabakat"
Option Explicit
Option Private Module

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


' Durable transaction journal stored in Bellek + optional local sidecar JSON
Public Sub GunlukKaydet(ByVal txId As String, ByVal hedefYol As String, ByVal durum As String, _
                        ByVal detay As String)
    Dim zaman As String
    zaman = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    BellekYaz "TX|" & txId, durum & vbTab & hedefYol & vbTab & zaman & vbTab & detay
    If durum = "COMMITTING" Or durum = "ROLLBACK_IN_PROGRESS" Or durum = "UNCERTAIN_REQUIRES_RECOVERY" Then
        BellekYaz "TX_ACTIVE|" & BH(hedefYol), txId & vbTab & durum & vbTab & zaman
    ElseIf durum = "COMMITTED_VERIFIED" Or durum = "ROLLED_BACK_VERIFIED" Or durum = "FAILED_SAFE" Then
        BellekYaz "TX_ACTIVE|" & BH(hedefYol), ""
    End If
    SidecarGunlukYaz txId, hedefYol, durum, zaman, detay
End Sub


Public Function BekleyenKurtarmaNotu(ByVal hedefYol As String) As String
    Dim v As String
    v = BellekOku("TX_ACTIVE|" & BH(hedefYol))
    If v <> "" Then BekleyenKurtarmaNotu = v
End Function


Private Sub SidecarGunlukYaz(ByVal txId As String, ByVal hedefYol As String, ByVal durum As String, _
                             ByVal zaman As String, ByVal detay As String)
    Dim klasor As String, dosya As String
    Dim f As Integer
    If hedefYol = "" Or InStr(hedefYol, "://") > 0 Then Exit Sub
    On Error GoTo Cikis
    klasor = Left$(hedefYol, InStrRev(hedefYol, "\")) & ".reconcilia-journal"
    If Dir(klasor, 16) = "" Then MkDir klasor
    dosya = klasor & "\" & txId & ".json"
    f = FreeFile
    Open dosya For Output As #f
    Print #f, "{""tx_id"":""" & txId & """,""state"":""" & durum & """,""updated_at"":""" & zaman & _
              """,""detail"":""" & Replace(Replace(detay, "\", "\\"), """", "'") & """}"
    Close #f
    Exit Sub
Cikis:
    On Error Resume Next
    If f > 0 Then Close #f
End Sub
