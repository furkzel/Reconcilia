Attribute VB_Name = "M16_Bellek"
Option Explicit

Private Declare PtrSafe Function CreateFileW Lib "kernel32" (ByVal fileName As LongPtr, ByVal access As Long, _
    ByVal shareMode As Long, ByVal security As LongPtr, ByVal disposition As Long, ByVal flags As Long, _
    ByVal templateFile As LongPtr) As LongPtr
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal handle As LongPtr) As Long
Private Declare PtrSafe Function WNetGetConnectionW Lib "mpr.dll" (ByVal localName As LongPtr, _
    ByVal remoteName As LongPtr, ByRef length As Long) As Long
Private Declare PtrSafe Function GetFileInformationByHandleEx Lib "kernel32" (ByVal h As LongPtr, _
    ByVal infoClass As Long, ByRef buffer As Long, ByVal size As Long) As Long
Private Declare PtrSafe Function GetDriveTypeW Lib "kernel32" (ByVal root As LongPtr) As Long
Private Declare PtrSafe Function GetLongPathNameW Lib "kernel32" (ByVal shortPath As LongPtr, _
    ByVal longPath As LongPtr, ByVal bufferSize As Long) As Long
Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" (ByVal path As LongPtr) As Long
Private Type WinFileInfo
    Attributes As Long
    CreationLow As Long
    CreationHigh As Long
    AccessLow As Long
    AccessHigh As Long
    WriteLow As Long
    WriteHigh As Long
    Volume As Long
    SizeHigh As Long
    SizeLow As Long
    Links As Long
    IndexHigh As Long
    IndexLow As Long
End Type
Private Declare PtrSafe Function GetFileInformationByHandle Lib "kernel32" (ByVal handle As LongPtr, _
    ByRef fileInfo As WinFileInfo) As Long
Private g_HedefKilitleri As Sozluk
Private g_DiskIzleri As Sozluk


' ============================================================
' AKTARIM PANELI  v1.1  -  M16_Bellek  (DURUM, BILDIRIM, KILIT)
'
'   BellekYaz / BellekOku : gizli "Bellek" sayfasinda anahtar/deger
'                           (Yenile'de silinmeyen durum: On Kontrol kaynak
'                           izi (K14), son aktarim semasi (K12) ...)
'   Bildir                : bilgilendirme mesajlari MODAL DEGIL. Seritteki
'                           bildirim seridine (son mesaj) ve Bellek'e
'                           (son 200, zaman damgali, Rapor satiriyla) yazilir.
'                           Karar gerektiren sorular MsgBox olarak kalir.
'   BildirimListesi       : seritteki bildirime tiklaninca son 5 mesaj
'   KilitAl / KilitBirak  : ana dosya yanina ".aplock" (kullanici, makine,
'                           zaman). Bayat kilit (Ayarlar: KILIT_DAKIKA)
'                           devralinir. Bulut / kaydedilmemis dosyada kilit
'                           kurulamaz: aktarim durmaz, soy notuna yazilir.
' ============================================================

Public Const BILDIRIM_ADI As String = "AP_BILDIRIM"
Public Const BILDIRIM_LISTE_ADI As String = "AP_BILDIRIM_LISTE"

Public Const BS_OK As String = "OK"
Public Const BS_BILGI As String = "BILGI"
Public Const BS_DIKKAT As String = "DIKKAT"
Public Const BS_ENGEL As String = "ENGEL"


Private Function BellekSayfasi() As Worksheet
    Dim ws As Worksheet
    Set ws = SayfaOlustur(SAYFA_BELLEK)
    SayfaAc ws
    If ws.Visible <> xlSheetVeryHidden Then ws.Visible = xlSheetVeryHidden
    If Trim$(GuvenliMetin(ws.Cells(1, BLK_ANAHTAR).Value)) = "" Then
        ws.Cells(1, BLK_ANAHTAR).Value = "ANAHTAR"
        ws.Cells(1, BLK_DEGER).Value = "DEGER"
        ws.Cells(1, BLK_ZAMAN).Value = "ZAMAN"
        ws.Cells(1, BLD_ZAMAN).Value = "BILDIRIM ZAMANI"
        ws.Cells(1, BLD_SEVIYE).Value = "SEVIYE"
        ws.Cells(1, BLD_BASLIK).Value = "BASLIK"
        ws.Cells(1, BLD_METIN).Value = "METIN"
        ws.Cells(1, BLD_RAPOR).Value = "RAPOR SATIRI"
    End If
    SayfaKilitle ws
    Set BellekSayfasi = ws
End Function


' ------------------------------------------------------------
'  ANAHTAR / DEGER
' ------------------------------------------------------------
Private Function BellekSatiri(ByVal ws As Worksheet, ByVal anahtar As String) As Long
    Dim son As Long, i As Long
    Dim v As Variant
    son = ws.Cells(ws.Rows.Count, BLK_ANAHTAR).End(xlUp).Row
    If son < 2 Then Exit Function
    v = SutunOku(ws, BLK_ANAHTAR, 2, son)
    For i = 1 To UBound(v, 1)
        If GuvenliMetin(v(i, 1)) = anahtar Then
            BellekSatiri = i + 1
            Exit Function
        End If
    Next i
End Function


Public Sub BellekYaz(ByVal anahtar As String, ByVal deger As String)
    Dim ws As Worksheet
    Dim r As Long
    Set ws = BellekSayfasi()
    SayfaAc ws
    r = BellekSatiri(ws, anahtar)
    If r = 0 Then r = ws.Cells(ws.Rows.Count, BLK_ANAHTAR).End(xlUp).Row + 1
    ws.Cells(r, BLK_ANAHTAR).Value = "'" & anahtar
    ws.Cells(r, BLK_DEGER).Value = HucreMetni(Left$(deger, 30000))
    ws.Cells(r, BLK_ZAMAN).Value = Now
    SayfaKilitle ws
End Sub


Public Function BellekOku(ByVal anahtar As String) As String
    Dim ws As Worksheet
    Dim r As Long
    If Not SayfaVarMi(SAYFA_BELLEK) Then Exit Function
    Set ws = ThisWorkbook.Worksheets(SAYFA_BELLEK)
    r = BellekSatiri(ws, anahtar)
    If r > 0 Then BellekOku = GuvenliMetin(ws.Cells(r, BLK_DEGER).Value)
End Function


Public Sub BellekOnekTemizle(ByVal onek As String)
    Dim ws As Worksheet
    Dim son As Long, i As Long, L As Long
    Dim v As Variant
    Dim ad As String

    If Not SayfaVarMi(SAYFA_BELLEK) Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(SAYFA_BELLEK)
    son = ws.Cells(ws.Rows.Count, BLK_ANAHTAR).End(xlUp).Row
    If son < 2 Then Exit Sub
    L = Len(onek)
    v = SutunOku(ws, BLK_ANAHTAR, 2, son)
    SayfaAc ws
    For i = 1 To UBound(v, 1)
        ad = GuvenliMetin(v(i, 1))
        If Left$(ad, L) = onek Then
            ws.Cells(i + 1, BLK_DEGER).Value = ""
            ws.Cells(i + 1, BLK_ZAMAN).Value = Now
        End If
    Next i
    SayfaKilitle ws
End Sub


Public Sub BellekCokluYaz(ByRef anahtarlar() As String, ByRef degerler() As String, ByVal adet As Long)
    Dim ws As Worksheet
    Dim son As Long, i As Long, r As Long, yeniSon As Long
    Dim v As Variant
    Dim yerler As Sozluk
    Dim ad As String

    If adet <= 0 Then Exit Sub
    Set ws = BellekSayfasi()
    SayfaAc ws
    son = ws.Cells(ws.Rows.Count, BLK_ANAHTAR).End(xlUp).Row
    Set yerler = New Sozluk
    If son >= 2 Then
        v = SutunOku(ws, BLK_ANAHTAR, 2, son)
        For i = 1 To UBound(v, 1)
            ad = GuvenliMetin(v(i, 1))
            If ad <> "" Then yerler.Item(ad) = i + 1
        Next i
    End If
    yeniSon = son
    If yeniSon < 1 Then yeniSon = 1
    For i = 1 To adet
        ad = anahtarlar(i)
        If yerler.Exists(ad) Then
            r = CLng(yerler.Item(ad))
        Else
            yeniSon = yeniSon + 1
            r = yeniSon
            yerler.Item(ad) = r
            ws.Cells(r, BLK_ANAHTAR).Value = "'" & ad
        End If
        ws.Cells(r, BLK_DEGER).Value = HucreMetni(Left$(degerler(i), 30000))
        ws.Cells(r, BLK_ZAMAN).Value = Now
    Next i
    SayfaKilitle ws
End Sub


' ------------------------------------------------------------
'  BILDIRIM SERIDI (UX-01)
' ------------------------------------------------------------
Public Sub Bildir(ByVal seviye As String, ByVal baslik As String, ByVal metin As String, _
                  Optional ByVal raporSatiri As Long = 0)

    Dim ws As Worksheet
    Dim r As Long, n As Long

    On Error GoTo Cikis
    Set ws = BellekSayfasi()
    SayfaAc ws
    r = ws.Cells(ws.Rows.Count, BLD_ZAMAN).End(xlUp).Row + 1
    If r < 2 Then r = 2
    ws.Cells(r, BLD_ZAMAN).Value = Now
    ws.Cells(r, BLD_SEVIYE).Value = seviye
    ws.Cells(r, BLD_BASLIK).Value = HucreMetni(baslik)
    ws.Cells(r, BLD_METIN).Value = HucreMetni(Left$(metin, 30000))
    If raporSatiri > 0 Then ws.Cells(r, BLD_RAPOR).Value = raporSatiri

    ' Halka: iki kat dolunca en eskiler atilir
    n = r - 1
    If n > 2 * BILDIRIM_TUTULAN Then
        ws.Range(ws.Cells(2, BLD_ZAMAN), ws.Cells(n - BILDIRIM_TUTULAN + 1, BLD_RAPOR)).Delete Shift:=xlUp
    End If
    SayfaKilitle ws

    BildirimSeridiniYaz
    DurumCubugu ""
    Exit Sub
Cikis:
    On Error Resume Next
    If Not ws Is Nothing Then SayfaKilitle ws

End Sub


' Seritteki tek satirlik bildirim: "hh:nn  BASLIK  ilk satir"
Public Sub BildirimSeridiniYaz()

    Dim pnl As Worksheet
    Dim ws As Worksheet
    Dim shp As Object
    Dim r As Long
    Dim seviye As String, metin As String, ilk As String

    On Error GoTo Cikis
    Set pnl = PanelSayfasi()
    If pnl Is Nothing Then Exit Sub
    SayfaAc pnl
    Set shp = pnl.Shapes(BILDIRIM_ADI)
    If Not SayfaVarMi(SAYFA_BELLEK) Then
        shp.TextFrame2.TextRange.Text = TR("Bildirim yok")
        GoTo Cikis
    End If
    Set ws = ThisWorkbook.Worksheets(SAYFA_BELLEK)
    r = ws.Cells(ws.Rows.Count, BLD_ZAMAN).End(xlUp).Row
    If r < 2 Then
        shp.TextFrame2.TextRange.Text = TR("Bildirim yok")
        GoTo Cikis
    End If
    seviye = GuvenliMetin(ws.Cells(r, BLD_SEVIYE).Value)
    ilk = Replace(GuvenliMetin(ws.Cells(r, BLD_METIN).Value), vbCr, "")
    If InStr(ilk, vbLf) > 0 Then ilk = Left$(ilk, InStr(ilk, vbLf) - 1)
    metin = BildirimGlifi(seviye) & "  " & Format$(ws.Cells(r, BLD_ZAMAN).Value, "hh:nn") & "  " & _
            GuvenliMetin(ws.Cells(r, BLD_BASLIK).Value) & "  " & ChrW(183) & "  " & Left$(ilk, 90)
    shp.TextFrame2.TextRange.Text = metin
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = BildirimRengi(seviye)
Cikis:
    On Error Resume Next
    If Not pnl Is Nothing Then SayfaKilitle pnl

End Sub


Public Function BildirimGlifi(ByVal seviye As String) As String
    Select Case seviye
        Case BS_OK:     BildirimGlifi = ChrW(10003)
        Case BS_DIKKAT: BildirimGlifi = "!"
        Case BS_ENGEL:  BildirimGlifi = ChrW(10005)
        Case Else:      BildirimGlifi = ChrW(8226)
    End Select
End Function


Public Function BildirimRengi(ByVal seviye As String) As Long
    Select Case seviye
        Case BS_OK:     BildirimRengi = Palet(prOk)
        Case BS_DIKKAT: BildirimRengi = Palet(prDikkat)
        Case BS_ENGEL:  BildirimRengi = Palet(prEngel)
        Case Else:      BildirimRengi = Palet(prIkincilMetin)
    End Select
End Function


' Bildirim seridine tiklaninca: son 5 bildirimi acar/kapatir. Listeye
' tiklamak en son bildirimin Rapor satirina gider.
Public Sub BildirimListesi()

    Dim pnl As Worksheet, ws As Worksheet
    Dim shp As Shape, serit As Shape
    Dim r As Long, i As Long
    Dim metin As String, ilk As String

    EkranKilitle
    On Error GoTo Cikis
    Set pnl = PanelSayfasi()
    SayfaAc pnl
    Set serit = pnl.Shapes(BILDIRIM_ADI)
    On Error Resume Next
    Set shp = pnl.Shapes(BILDIRIM_LISTE_ADI)
    On Error GoTo Cikis
    If Not shp Is Nothing Then
        shp.Delete
        GoTo Cikis
    End If
    If SayfaVarMi(SAYFA_BELLEK) Then
        Set ws = ThisWorkbook.Worksheets(SAYFA_BELLEK)
        r = ws.Cells(ws.Rows.Count, BLD_ZAMAN).End(xlUp).Row
        For i = r To 2 Step -1
            If r - i >= BILDIRIM_GOSTERILEN Then Exit For
            ilk = Replace(GuvenliMetin(ws.Cells(i, BLD_METIN).Value), vbCr, "")
            If InStr(ilk, vbLf) > 0 Then ilk = Left$(ilk, InStr(ilk, vbLf) - 1)
            metin = metin & BildirimGlifi(GuvenliMetin(ws.Cells(i, BLD_SEVIYE).Value)) & "  " & _
                    Format$(ws.Cells(i, BLD_ZAMAN).Value, "dd.mm hh:nn") & "   " & _
                    GuvenliMetin(ws.Cells(i, BLD_BASLIK).Value) & "  " & ChrW(183) & "  " & Left$(ilk, 110) & vbLf
        Next i
    End If
    If metin = "" Then metin = TR("Bildirim yok") & vbLf
    metin = metin & TR("T#iklay#in: Rapor'da son kayda git")

    Set shp = pnl.Shapes.AddShape(1, serit.Left, serit.Top + serit.Height + 2, serit.Width + 160, _
                                  (BILDIRIM_GOSTERILEN + 1) * 15 + 10)
    shp.Name = BILDIRIM_LISTE_ADI
    shp.Fill.ForeColor.RGB = Palet(prZemin)
    shp.Line.ForeColor.RGB = Palet(prCizgi)
    shp.Line.Weight = 0.75
    shp.Shadow.Visible = 0
    shp.OnAction = "BildirimRaporaGit"
    With shp.TextFrame2
        .MarginLeft = 8
        .MarginRight = 8
        .MarginTop = 4
        .MarginBottom = 4
        .WordWrap = 0
        .TextRange.Text = metin
        .TextRange.Font.Name = PANEL_YAZI_TIPI
        .TextRange.Font.Size = YZ_DIPNOT
        .TextRange.Font.Fill.ForeColor.RGB = Palet(prMetin)
        .TextRange.ParagraphFormat.Alignment = 1
    End With
    shp.Placement = xlFreeFloating
    shp.ZOrder 0
Cikis:
    On Error Resume Next
    If Not pnl Is Nothing Then SayfaKilitle pnl
    EkranAc
End Sub


Public Sub BildirimRaporaGit()
    Dim ws As Worksheet
    Dim r As Long, i As Long, satir As Long
    On Error Resume Next
    PanelSayfasi().Shapes(BILDIRIM_LISTE_ADI).Delete
    If SayfaVarMi(SAYFA_BELLEK) Then
        Set ws = ThisWorkbook.Worksheets(SAYFA_BELLEK)
        r = ws.Cells(ws.Rows.Count, BLD_ZAMAN).End(xlUp).Row
        For i = r To 2 Step -1
            satir = GuvenliSayi(ws.Cells(i, BLD_RAPOR).Value)
            If satir > 0 Then Exit For
        Next i
    End If
    ThisWorkbook.Worksheets(SAYFA_RAPOR).Activate
    If satir > 0 Then
        ActiveWindow.ScrollRow = satir
        ThisWorkbook.Worksheets(SAYFA_RAPOR).Cells(satir, R_ACIKLAMA).Select
    End If
    On Error GoTo 0
End Sub


' ------------------------------------------------------------
'  ANA DOSYA KILIDI (M12)
' ------------------------------------------------------------

Public Function DosyaKimlikYolu(ByVal yol As String) As String
    Dim ag As String, n As Long, tip As Long
    If Left$(yol, 4) = "\\?\" Or Left$(yol, 4) = "\\.\" Then Exit Function
    If Left$(yol, 2) = "\\" Then
        DosyaKimlikYolu = yol
    ElseIf Mid$(yol, 2, 2) = ":\" Then
        tip = GetDriveTypeW(StrPtr(Left$(yol, 3)))
        If tip = 3 Then
            DosyaKimlikYolu = yol
        ElseIf tip = 4 Then
            n = 32768
            ag = String$(n, vbNullChar)
            If WNetGetConnectionW(StrPtr(Left$(yol, 2)), StrPtr(ag), n) <> 0 Then Exit Function
            If Left$(ag, 2) <> "\\" Then Exit Function
            DosyaKimlikYolu = Left$(ag, InStr(ag, vbNullChar) - 1) & Mid$(yol, 3)
        End If
    End If
End Function

Private Function GuvenliKonum(ByVal yol As String) As Boolean
    Dim tur As Variant, n As Long, kok As Long, oz As Long
    If Len(yol) = 0 Then Exit Function
    For Each tur In Array("onedrive", "sharepoint", "dropbox", "google drive", "icloud", "davwwwroot")
        If InStr(1, yol, CStr(tur), vbTextCompare) > 0 Then Exit Function
    Next tur
    kok = 3
    If Left$(yol, 2) = "\\" Then
        kok = InStr(3, yol, "\")
        If kok < 4 Then Exit Function
        kok = InStr(kok + 1, yol, "\")
        If kok = 0 Then Exit Function
    End If
    Do
        oz = GetFileAttributesW(StrPtr(yol))
        If oz = -1 Or (oz And &H400) <> 0 Then Exit Function
        n = InStrRev(yol, "\")
        If n <= kok Then Exit Do
        yol = Left$(yol, n - 1)
    Loop
    GuvenliKonum = True
End Function

Public Function YerelPanelUygun() As Boolean
    Dim yol As String
    yol = DosyaKimlikYolu(ThisWorkbook.FullName)
    If Left$(yol, 2) = "\\" Then Exit Function
    YerelPanelUygun = GuvenliKonum(yol)
End Function

Public Function DiskKimligi(ByVal wb As Workbook) As String
    Dim h As LongPtr, bilgi As WinFileInfo, yol As String, ok As Long
    Dim protokol(0 To 63) As Long
    yol = DosyaKimlikYolu(wb.FullName)
    If Not GuvenliKonum(yol) Then Exit Function
    h = CreateFileW(StrPtr(yol), 0, 7, 0, 3, &H80, 0)
    If h = -1 Then Exit Function
    ok = GetFileInformationByHandle(h, bilgi)
    If Left$(yol, 2) = "\\" Then
        If GetFileInformationByHandleEx(h, 13, protokol(0), 256) = 0 Then ok = 0
        If protokol(1) <> &H20000 Then ok = 0
    End If
    CloseHandle h
    If ok = 0 Or bilgi.Links <> 1 Then Exit Function
    DiskKimligi = LCase$(yol) & "|" & bilgi.Volume & "|" & bilgi.IndexHigh & "|" & bilgi.IndexLow & "|" & _
                  bilgi.SizeHigh & "|" & bilgi.SizeLow & "|" & bilgi.WriteHigh & "|" & bilgi.WriteLow
End Function

Public Sub KilitDurumunuDogrula(ByVal wb As Workbook, ByVal kayitOncesi As Boolean)
    Dim h As LongPtr, bilgi As WinFileInfo
    h = g_HedefKilitleri.Item(wb.FullName)
    If GetFileInformationByHandle(h, bilgi) = 0 Then Err.Raise vbObjectError + 1132, , "K26: Kilit kayboldu."
    If kayitOncesi Then
        If DiskKimligi(wb) <> g_DiskIzleri.Item(wb.FullName) Then Err.Raise vbObjectError + 1133, , "K14: Diskteki hedef degisti."
    End If
End Sub

Private Function KilitYok(ByVal yol As String) As Boolean
    If GetFileAttributesW(StrPtr(yol)) = -1 Then KilitYok = (Err.LastDllError = 2)
End Function

Public Function KilitYolunuDogrula(ByVal wb As Workbook) As String
    Dim yol As String, kisaYol As String, tamYol As String, yolParcasi As String
    Dim ayirac As Long, uzunluk As Long, nitelik As Long, tur As Variant
    Dim targetHandle As LongPtr, info As WinFileInfo, readInfo As Long
    If wb Is Nothing Then Exit Function
    If wb.ReadOnly Or Len(wb.Path) = 0 Then Exit Function
    Dim protokol(0 To 63) As Long
    If Not YerelPanelUygun() Then Exit Function
    kisaYol = DosyaKimlikYolu(wb.FullName)
    If Not GuvenliKonum(kisaYol) Then Exit Function
    tamYol = String$(32768, vbNullChar)
    uzunluk = GetLongPathNameW(StrPtr(kisaYol), StrPtr(tamYol), Len(tamYol))
    If uzunluk = 0 Or uzunluk >= Len(tamYol) Then Exit Function
    tamYol = Left$(tamYol, uzunluk)
    If Not GuvenliKonum(tamYol) Then Exit Function
    targetHandle = CreateFileW(StrPtr(tamYol), 0, 7, 0, 3, &H80, 0)
    If targetHandle = -1 Then Exit Function
    readInfo = GetFileInformationByHandle(targetHandle, info)
    If Left$(tamYol, 2) = "\\" Then
        If GetFileInformationByHandleEx(targetHandle, 13, protokol(0), 256) = 0 Then readInfo = 0
        If protokol(1) <> &H20000 Then readInfo = 0
    End If
    CloseHandle targetHandle
    If readInfo = 0 Or info.Links <> 1 Then Exit Function
    ayirac = InStrRev(tamYol, "\")
    yol = Left$(tamYol, ayirac) & "." & Mid$(tamYol, ayirac + 1)
    If Not KilitYok(tamYol & KILIT_UZANTI) Then Exit Function
    If Not KilitYok(yol & ".reconcilia.lock") Then Exit Function
    yol = yol & ".reconcilia-v1.lock"
    nitelik = GetFileAttributesW(StrPtr(yol))
    If nitelik <> -1 And (nitelik And &H400) <> 0 Then Exit Function
    KilitYolunuDogrula = yol
End Function

Private Function HedefKilidiAc(ByVal wb As Workbook) As LongPtr
    Dim yol As String
    HedefKilidiAc = -1
    yol = KilitYolunuDogrula(wb)
    Dim h As LongPtr, bilgi As WinFileInfo
    If yol = "" Then Exit Function
    h = CreateFileW(StrPtr(yol), &HC0000000, 0, 0, 4, &H200080, 0)
    If h = -1 Then Exit Function
    If GetFileInformationByHandle(h, bilgi) = 0 Or bilgi.Links <> 1 Or (bilgi.Attributes And &H400) <> 0 Then
        CloseHandle h
        Exit Function
    End If
    HedefKilidiAc = h
End Function

Public Function KilitBaskasinda(ByVal wb As Workbook, ByRef sahip As String, ByRef zaman As String) As Boolean
    Dim handle As LongPtr
    zaman = ""
    sahip = "Baska oturum, erisim engeli veya dogrulanamayan konum"
    KilitBaskasinda = True
    On Error GoTo Son
    Dim aday As String
    aday = KilitYolunuDogrula(wb)
    If aday = "" Then Exit Function
    If GetFileAttributesW(StrPtr(aday)) = -1 Then
        If Err.LastDllError <> 2 Then Exit Function
    Else
        handle = CreateFileW(StrPtr(aday), &HC0000000, 0, 0, 3, &H80, 0)
        If handle = -1 Then Exit Function
        CloseHandle handle
    End If
    KilitBaskasinda = False
    sahip = ""
Son:
End Function

Public Function KilitAl(ByVal wb As Workbook) As String
    Dim handle As LongPtr
    KilitAl = "Hedef kilitli, salt okunur veya yerel/SMB konumu dogrulanamadi."
    On Error GoTo Hata
    If g_HedefKilitleri Is Nothing Then Set g_HedefKilitleri = New Sozluk
    If g_HedefKilitleri.Exists(wb.FullName) Then Exit Function
    handle = HedefKilidiAc(wb)
    If handle = -1 Then Exit Function
    Dim iz As String
    iz = DiskKimligi(wb)
    If iz = "" Then GoTo Hata
    If g_DiskIzleri Is Nothing Then Set g_DiskIzleri = New Sozluk
    g_DiskIzleri.Item(wb.FullName) = iz
    g_HedefKilitleri.Add wb.FullName, handle
    KilitAl = ""
    Exit Function
Hata:
    If handle <> 0 And handle <> -1 Then CloseHandle handle
End Function

Public Sub KilitBirak(ByVal wb As Workbook)
    Dim handle As LongPtr, yol As String
    If g_HedefKilitleri Is Nothing Or wb Is Nothing Then Exit Sub
    yol = wb.FullName
    If Not g_HedefKilitleri.Exists(yol) Then Exit Sub
    handle = g_HedefKilitleri.Item(yol)
    CloseHandle handle
    g_HedefKilitleri.Remove yol
    g_DiskIzleri.Remove yol
End Sub
