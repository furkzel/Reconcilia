Attribute VB_Name = "M09_Kilavuz"
Option Explicit

' ============================================================
' RECONCILIA v2.0  -  M09_Kilavuz  (KULLANIM KILAVUZU)
'
'   Kilavuz     : bolum bolum acilip kapanan kullanim kilavuzu
'
' TURKCE KARAKTER: metinler ASCII yazilir, "#" kisaltmalari TR()
' ile Turkce harfe cevrilir (bkz. M02_Yardimci.TR):
'   #i #I #s #S #g #G #u #U #o #O #c #C   #a = a(sapkali)  #- uzun tire
'   #> ok  #* orta nokta  ## = #
'
' KILAVUZ SAYFASI YERLESIMI:
'   C sutunu metin; H (gizli) satir turu: B baslik, G govde; I (gizli)
'   bolum no. Govdeler Excel gruplamasiyla gruplanir (makro kapaliyken
'   soldaki +/- ile acilir). Basliklar tiklanabilir sekillerdir
'   (OnAction = KilavuzTikla).
'
' METNI DEGISTIRMEK: K.. (kilavuz) prosedurlerini duzenleyin.
' Satir turleri: P paragraf, A alt baslik, M madde, N adim,
' D dikkat kutusu, I ipucu kutusu, T "terim | aciklama", K kod.
' ============================================================

Private Const K_METIN As Long = 3
Private Const K_TUR As Long = 8
Private Const K_NO As Long = 9
Private Const K_EN_FAZLA_BOLUM As Long = 30

Private g_KWs As Worksheet
Private g_KSatir As Long
Private g_KBolum As Long
Private g_KBolumSay As Long         ' bolumler gosterim sirasiyla numaralanir
Private g_ExcelDili As String


Public Function ExcelDili() As String
    If g_ExcelDili = "" Then
        On Error Resume Next
        g_ExcelDili = LCase$(GetSetting("ReconciliaExcel", "Preferences", "Language", "tr"))
        On Error GoTo 0
        If g_ExcelDili <> "en" And g_ExcelDili <> "fr" Then g_ExcelDili = "tr"
    End If
    ExcelDili = g_ExcelDili
End Function


' VBA sources remain ASCII for reliable round-trip through Excel's code page.
Public Function ExcelMetni(ByVal turkce As String, ByVal ingilizce As String, ByVal fransizca As String) As String
    Select Case ExcelDili()
        Case "en": ExcelMetni = ingilizce
        Case "fr": ExcelMetni = FransizcaHarfler(fransizca)
        Case Else: ExcelMetni = TR(turkce)
    End Select
    If ExcelMetni = "" And turkce <> "" Then ExcelMetni = TR(turkce) & " [TR]"
End Function


Private Function FransizcaHarfler(ByVal metin As String) As String
    metin = Replace(metin, "#e", ChrW(233))  ' e acute
    metin = Replace(metin, "#E", ChrW(201))
    metin = Replace(metin, "#b", ChrW(232))  ' e grave
    metin = Replace(metin, "#B", ChrW(200))
    metin = Replace(metin, "#q", ChrW(234))  ' e circumflex
    metin = Replace(metin, "#a", ChrW(224))  ' a grave
    metin = Replace(metin, "#d", ChrW(226))  ' a circumflex
    metin = Replace(metin, "#c", ChrW(231))
    metin = Replace(metin, "#i", ChrW(238))  ' i circumflex
    metin = Replace(metin, "#o", ChrW(244))
    metin = Replace(metin, "#O", ChrW(212))
    metin = Replace(metin, "#v", ChrW(251))
    FransizcaHarfler = Replace(metin, "#u", ChrW(249))  ' u grave
End Function


Public Sub ExcelDiliSec()
    Dim dil As String, kayitEdildi As Boolean

    dil = LCase$(Trim$(InputBox("T" & ChrW(252) & "rk" & ChrW(231) & "e (tr)  /  English (en)  /  Fran" & ChrW(231) & "ais (fr)", _
                               "Dil / Language / Langue", ExcelDili())))
    If dil = "" Then Exit Sub
    If dil <> "tr" And dil <> "en" And dil <> "fr" Then
        DurumCubugu "Dil / Language / Langue: tr / en / fr"
        Exit Sub
    End If
    g_ExcelDili = dil
    On Error Resume Next
    Err.Clear
    SaveSetting "ReconciliaExcel", "Preferences", "Language", dil
    kayitEdildi = (Err.Number = 0)
    On Error GoTo 0
    PanelDiliGuncelle
    KilavuzAc
    If Not kayitEdildi Then
        DurumCubugu ExcelMetni("Dil bu oturumda kullan#il#ir.", "Language applies for this session.", _
                               "La langue s'applique #a cette session.")
    End If
End Sub


' ============================================================
'  KILAVUZ: kurma
' ============================================================
Public Sub KilavuzKur()

    Dim ws As Worksheet
    Dim eskiSayfa As Object
    Dim i As Long

    On Error GoTo Hata
    Set eskiSayfa = ActiveSheet

    Set ws = KilavuzSayfasi()
    Set g_KWs = ws

    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next i
    On Error Resume Next
    ws.Cells.ClearOutline
    On Error GoTo Hata
    ws.UsedRange.Clear
    ws.Rows.Hidden = False
    ws.Cells.RowHeight = 15
    ws.Cells.Font.Name = PANEL_YAZI_TIPI
    ws.Cells.Font.Size = YZ_GOVDE
    ws.Columns(1).ColumnWidth = 2
    ws.Columns(2).ColumnWidth = 4
    ws.Columns(K_METIN).ColumnWidth = 105
    ws.Columns(4).ColumnWidth = 2
    ws.Columns(K_TUR).Hidden = True
    ws.Columns(K_NO).Hidden = True
    ws.Outline.SummaryRow = xlAbove

    KBaslikAlani ws
    g_KSatir = 6
    g_KBolumSay = 0
    If ExcelDili() = "tr" Then
        KBolumleriYaz
    Else
        KOperaYardimYaz
    End If
    ws.Cells(1, K_TUR).Value = ExcelDili()
    KBitir ws

    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.ScrollRow = 1
    ws.Range("A1").Select
    On Error Resume Next
    If Not eskiSayfa Is Nothing Then eskiSayfa.Activate
    On Error GoTo 0
    Exit Sub

Hata:
    Bildir BS_DIKKAT, "Kilavuz", "KILAVUZ KURULAMADI" & vbNewLine & vbNewLine & _
           "Hata : " & Err.Number & " - " & Err.Description

End Sub


' Kilavuz sayfasini bulur; yoksa bos "Sheet1/Sayfa1" varsa onu, o da
' yoksa yeni bir sayfayi en basa ekleyip adlandirir.
Private Function KilavuzSayfasi() As Worksheet

    Dim ws As Worksheet

    Set ws = KVarOlanSayfa()
    If Not ws Is Nothing Then
        Set KilavuzSayfasi = ws
        Exit Function
    End If

    For Each ws In ThisWorkbook.Worksheets
        Select Case BH(Replace(ws.Name, " ", ""))
            Case "SHEET1", "SAYFA1", "FEUIL1", "TABELLE1", "KILAVUZ"
                If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then
                    ws.Name = KilavuzAdi()
                    Set KilavuzSayfasi = ws
                    Exit Function
                End If
        End Select
    Next ws

    Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Sheets(1))
    ws.Name = KilavuzAdi()
    Set KilavuzSayfasi = ws

End Function


Private Sub KBaslikAlani(ByVal ws As Worksheet)

    ws.Rows(1).RowHeight = 10

    With ws.Cells(2, K_METIN)
        .Value = ExcelMetni("Reconcilia Excel  #-  Kullan#im k#ilavuzu", "Reconcilia Excel user guide", "Guide de Reconcilia Excel")
        .Font.Size = YZ_BASLIK
        .Font.Bold = True
        .Font.Color = Palet(prMarka)
    End With
    ws.Rows(2).RowHeight = 34

    With ws.Cells(3, K_METIN)
        .Value = ExcelMetni("Ayl#ik hasar aktar#im#i ve mutabakat", "Monthly claims transfer and reconciliation", _
                            "Transfert mensuel et rapprochement des sinistres") & "  " & ChrW(183) & "  " & SURUM
        .Font.Italic = True
        .Font.Color = Palet(prIkincilMetin)
    End With

    With ws.Cells(4, K_METIN)
        .Value = ExcelMetni("A#cmak i#cin ba#sl#i#ga t#iklay#in. Makrolar kapal#iysa soldaki + i#saretlerini kullan#in.", _
                            "Select a heading to expand it. Use the + signs on the left if macros are disabled.", _
                            "Cliquez sur un titre pour l'ouvrir. Si les macros sont d#esactiv#ees, utilisez les signes + #a gauche.")
        .WrapText = True
        .VerticalAlignment = xlTop
        .Font.Color = Palet(prIkincilMetin)
    End With
    ws.Rows(4).RowHeight = 32
    ws.Rows(5).RowHeight = 30
    ws.Rows(6).RowHeight = 8

    KButon ws, ExcelMetni("T#um#un#u a#c", "Expand all", "Tout d#evelopper"), _
           "KilavuzTumunuAc", ws.Cells(5, K_METIN).Left, ws.Cells(5, K_METIN).Top + 3, 120
    KButon ws, ExcelMetni("T#um#un#u kapat", "Collapse all", "Tout r#eduire"), _
           "KilavuzTumunuKapat", ws.Cells(5, K_METIN).Left + 130, ws.Cells(5, K_METIN).Top + 3, 120
    KButon ws, ExcelMetni("Panele d#on", "Back to panel", "Retour au panneau"), _
           "KilavuzPaneleDon", ws.Cells(5, K_METIN).Left + 260, ws.Cells(5, K_METIN).Top + 3, 120
    KButon ws, "Dil / Language / Langue", "ExcelDiliSec", ws.Cells(5, K_METIN).Left + 390, ws.Cells(5, K_METIN).Top + 3, 126

End Sub


Private Sub KButon(ByVal ws As Worksheet, ByVal metin As String, ByVal makro As String, _
                   ByVal sol As Double, ByVal ust As Double, ByVal genislik As Double)

    Dim shp As Shape

    Set shp = ws.Shapes.AddShape(5, sol, ust, genislik, 24)
    shp.Name = "KLV_DUGME_" & makro
    shp.OnAction = makro
    shp.Fill.ForeColor.RGB = Palet(prMarkaZemin)
    shp.Line.ForeColor.RGB = Palet(prMarka)
    With shp.TextFrame2
        .TextRange.Text = metin
        .TextRange.Font.Name = PANEL_YAZI_TIPI
        .TextRange.Font.Size = YZ_GOVDE
        .TextRange.Font.Bold = -1
        .TextRange.Font.Fill.ForeColor.RGB = Palet(prMarka)
        .TextRange.ParagraphFormat.Alignment = 2
        .VerticalAnchor = 3
    End With
    shp.Placement = xlFreeFloating

End Sub


Private Sub KBolum(ByVal no As Long, ByVal baslik As String)

    ' Numara gosterim sirasindan gelir (prosedur adindaki numara degil):
    ' yeni bolum araya eklendiginde basliklar 1, 2, 3 ... diye kalir.
    g_KBolumSay = g_KBolumSay + 1
    no = g_KBolumSay

    g_KSatir = g_KSatir + 1
    g_KWs.Rows(g_KSatir).RowHeight = 6

    g_KSatir = g_KSatir + 1
    g_KBolum = no
    g_KWs.Cells(g_KSatir, K_TUR).Value = "B"
    g_KWs.Cells(g_KSatir, K_NO).Value = no
    g_KWs.Rows(g_KSatir).RowHeight = 30

    With g_KWs.Range(g_KWs.Cells(g_KSatir, 2), g_KWs.Cells(g_KSatir, K_METIN))
        .Interior.Color = Palet(prMetin)
        .Font.Color = Palet(prZemin)
        .Font.Bold = True
        .Font.Size = YZ_BASLIK
        .VerticalAlignment = xlCenter
    End With
    g_KWs.Cells(g_KSatir, K_METIN).Value = HucreMetni(no & ".  " & TR(baslik))

    KSatir "B", ""

End Sub


Private Sub KSatir(ByVal tur As String, ByVal metin As String)

    Dim h As Range
    Dim p As Long
    Dim terim As String, aciklama As String

    g_KSatir = g_KSatir + 1
    Set h = g_KWs.Cells(g_KSatir, K_METIN)
    g_KWs.Cells(g_KSatir, K_TUR).Value = "G"
    g_KWs.Cells(g_KSatir, K_NO).Value = g_KBolum

    h.WrapText = True
    h.VerticalAlignment = xlTop
    metin = TR(metin)

    Select Case tur
        Case "P"
            h.Value = HucreMetni(metin)
        Case "A"
            h.Value = HucreMetni(metin)
            h.Font.Bold = True
            h.Font.Size = YZ_BOLUM
            h.Font.Color = Palet(prMarka)
        Case "M"
            h.Value = HucreMetni(ChrW(8226) & "  " & metin)
            h.IndentLevel = 1
        Case "N"
            h.Value = HucreMetni(metin)
            h.IndentLevel = 1
        Case "D"
            h.Value = HucreMetni(metin)
            h.IndentLevel = 1
            h.Interior.Color = Palet(prDikkatZemin)
            h.Borders(xlEdgeLeft).Color = Palet(prDikkat)
            h.Borders(xlEdgeLeft).Weight = xlThick
        Case "I"
            h.Value = HucreMetni(metin)
            h.IndentLevel = 1
            h.Interior.Color = Palet(prOkZemin)
            h.Borders(xlEdgeLeft).Color = Palet(prOk)
            h.Borders(xlEdgeLeft).Weight = xlThick
        Case "T"
            p = InStr(metin, "|")
            If p > 0 Then
                terim = Trim$(Left$(metin, p - 1))
                aciklama = Trim$(Mid$(metin, p + 1))
            Else
                terim = metin
                aciklama = ""
            End If
            h.Value = HucreMetni(terim & "   " & ChrW(8212) & "   " & aciklama)
            h.IndentLevel = 1
            On Error Resume Next
            h.Characters(1, Len(terim)).Font.Bold = True
            h.Characters(1, Len(terim)).Font.Color = Palet(prMarka)
            On Error GoTo 0
        Case "K"
            h.Value = HucreMetni(metin)
            h.IndentLevel = 1
            h.Font.Name = "Consolas"
            h.Interior.Color = Palet(prYuzey)
        Case Else
            h.Value = ""
    End Select

End Sub


' Satir yukseklikleri, gruplar, baslik sekilleri; hepsi kapali baslar
Private Sub KBitir(ByVal ws As Worksheet)

    Dim bas() As Long, ilk() As Long, son() As Long
    Dim n As Long, r As Long, adet As Long

    adet = KBolumleriBul(ws, bas, ilk, son)

    For n = 1 To adet
        If ilk(n) > 0 Then
            ws.Range(ws.Rows(ilk(n)), ws.Rows(son(n))).AutoFit
            For r = ilk(n) To son(n)
                If Trim$(GuvenliMetin(ws.Cells(r, K_METIN).Value)) = "" Then
                    ws.Rows(r).RowHeight = 6
                ElseIf ws.Rows(r).RowHeight < 400 Then
                    ws.Rows(r).RowHeight = ws.Rows(r).RowHeight + 4
                End If
            Next r
            ws.Rows(son(n)).RowHeight = ws.Rows(son(n)).RowHeight + 6
            ws.Range(ws.Rows(ilk(n)), ws.Rows(son(n))).Group
        End If
    Next n

    For n = 1 To adet
        If bas(n) > 0 Then KBaslikSekli ws, n, bas(n)
    Next n

    KHepsi ws, False

End Sub


Private Sub KBaslikSekli(ByVal ws As Worksheet, ByVal n As Long, ByVal satir As Long)

    Dim shp As Shape
    Dim sol As Double, genislik As Double

    sol = ws.Cells(satir, 2).Left
    genislik = ws.Cells(satir, 2).Width + ws.Cells(satir, K_METIN).Width

    Set shp = ws.Shapes.AddShape(5, sol, ws.Rows(satir).Top + 2, genislik, ws.Rows(satir).Height - 4)
    shp.Name = "KLV_B_" & n
    shp.OnAction = "KilavuzTikla"
    shp.Fill.ForeColor.RGB = Palet(prMetin)
    shp.Line.Visible = 0
    With shp.TextFrame2
        .TextRange.Text = ChrW(9654) & "    " & GuvenliMetin(ws.Cells(satir, K_METIN).Value)
        .TextRange.Font.Name = PANEL_YAZI_TIPI
        .TextRange.Font.Size = YZ_BASLIK
        .TextRange.Font.Bold = -1
        .TextRange.Font.Fill.ForeColor.RGB = Palet(prZemin)
        .TextRange.ParagraphFormat.Alignment = 1
        .VerticalAnchor = 3
        .MarginLeft = 12
        .WordWrap = 0
    End With
    shp.Placement = xlMove

End Sub


' Bolumlerin baslik ve govde satirlarini bulur. Donus: bolum sayisi.
Private Function KBolumleriBul(ByVal ws As Worksheet, bas() As Long, ilk() As Long, son() As Long) As Long

    Dim sonSatir As Long, r As Long, n As Long, enBuyuk As Long
    Dim tur As String

    ReDim bas(1 To K_EN_FAZLA_BOLUM)
    ReDim ilk(1 To K_EN_FAZLA_BOLUM)
    ReDim son(1 To K_EN_FAZLA_BOLUM)

    ' End(xlUp) gizli satirlari atlar; kapali son bolum bulunamazdi
    sonSatir = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    For r = 1 To sonSatir
        tur = GuvenliMetin(ws.Cells(r, K_TUR).Value)
        If tur = "B" Or tur = "G" Then
            n = GuvenliSayi(ws.Cells(r, K_NO).Value)
            If n >= 1 And n <= K_EN_FAZLA_BOLUM Then
                If tur = "B" Then
                    bas(n) = r
                Else
                    If ilk(n) = 0 Then ilk(n) = r
                    son(n) = r
                End If
                If n > enBuyuk Then enBuyuk = n
            End If
        End If
    Next r

    KBolumleriBul = enBuyuk

End Function


' ============================================================
'  KILAVUZ: acma / kapama
' ============================================================
Public Sub KilavuzTikla()
    Dim ad As String
    On Error Resume Next
    ad = CStr(Application.Caller)
    On Error GoTo 0
    If Left$(ad, 6) = "KLV_B_" Then KBolumAcKapa CLng(Mid$(ad, 7))
End Sub


Public Sub KilavuzTumunuAc()
    Dim ws As Worksheet
    Set ws = KVarOlanSayfa()
    If ws Is Nothing Then Exit Sub
    Application.ScreenUpdating = False
    KHepsi ws, True
    Application.ScreenUpdating = True
End Sub


Public Sub KilavuzTumunuKapat()
    Dim ws As Worksheet
    Set ws = KVarOlanSayfa()
    If ws Is Nothing Then Exit Sub
    Application.ScreenUpdating = False
    KHepsi ws, False
    Application.ScreenUpdating = True
    On Error Resume Next
    ActiveWindow.ScrollRow = 1
    On Error GoTo 0
End Sub


Public Sub KilavuzPaneleDon()
    PaneleGit AktifBlok()
End Sub


' KILAVUZ butonundan: sayfa yoksa kurar, sonra acar
Public Sub KilavuzAc()

    Dim ws As Worksheet

    Set ws = KVarOlanSayfa()
    If ws Is Nothing Then
        KilavuzKur
        Set ws = KVarOlanSayfa()
    ElseIf Trim$(GuvenliMetin(ws.Cells(2, K_METIN).Value)) = "" Or ws.Cells(1, K_TUR).Value <> ExcelDili() Then
        KilavuzKur
    End If

    If Not ws Is Nothing Then
        ws.Activate
        On Error Resume Next
        ActiveWindow.ScrollRow = 1
        On Error GoTo 0
    End If

End Sub


Private Function KVarOlanSayfa() As Worksheet
    On Error Resume Next
    Set KVarOlanSayfa = ThisWorkbook.Worksheets(KilavuzAdi())
    On Error GoTo 0
End Function


Private Sub KBolumAcKapa(ByVal n As Long)

    Dim ws As Worksheet
    Dim bas() As Long, ilk() As Long, son() As Long
    Dim adet As Long, m As Long
    Dim acikti As Boolean

    Set ws = KVarOlanSayfa()
    If ws Is Nothing Then Exit Sub

    adet = KBolumleriBul(ws, bas, ilk, son)
    If n < 1 Or n > adet Then Exit Sub
    If ilk(n) = 0 Then Exit Sub

    acikti = Not ws.Rows(ilk(n)).Hidden
    Application.ScreenUpdating = False

    For m = 1 To adet
        If ilk(m) > 0 And m <> n Then
            ws.Range(ws.Rows(ilk(m)), ws.Rows(son(m))).Hidden = True
            KIsaretle ws, m, False
        End If
    Next m

    ws.Range(ws.Rows(ilk(n)), ws.Rows(son(n))).Hidden = acikti
    KIsaretle ws, n, Not acikti
    KSekilleriHizala ws, bas, adet
    Application.ScreenUpdating = True

    If Not acikti Then
        On Error Resume Next
        If ActiveSheet Is ws Then
            If bas(n) > 2 Then
                ActiveWindow.ScrollRow = bas(n) - 1
            Else
                ActiveWindow.ScrollRow = 1
            End If
        End If
        On Error GoTo 0
    End If

End Sub


Private Sub KHepsi(ByVal ws As Worksheet, ByVal ac As Boolean)

    Dim bas() As Long, ilk() As Long, son() As Long
    Dim adet As Long, n As Long

    adet = KBolumleriBul(ws, bas, ilk, son)
    For n = 1 To adet
        If ilk(n) > 0 Then
            ws.Range(ws.Rows(ilk(n)), ws.Rows(son(n))).Hidden = Not ac
            KIsaretle ws, n, ac
        End If
    Next n
    KSekilleriHizala ws, bas, adet

End Sub


Private Sub KIsaretle(ByVal ws As Worksheet, ByVal n As Long, ByVal acik As Boolean)

    Dim shp As Shape

    On Error Resume Next
    Set shp = ws.Shapes("KLV_B_" & n)
    If shp Is Nothing Then Exit Sub
    If acik Then
        shp.TextFrame2.TextRange.Characters(1, 1).Text = ChrW(9660)
        shp.Fill.ForeColor.RGB = Palet(prMarka)
    Else
        shp.TextFrame2.TextRange.Characters(1, 1).Text = ChrW(9654)
        shp.Fill.ForeColor.RGB = Palet(prMetin)
    End If
    On Error GoTo 0

End Sub


Private Sub KSekilleriHizala(ByVal ws As Worksheet, bas() As Long, ByVal adet As Long)

    Dim shp As Shape
    Dim n As Long

    On Error Resume Next
    For n = 1 To adet
        If bas(n) > 0 Then
            Set shp = Nothing
            Set shp = ws.Shapes("KLV_B_" & n)
            If Not shp Is Nothing Then
                shp.Top = ws.Rows(bas(n)).Top + 2
                shp.Height = ws.Rows(bas(n)).Height - 4
                shp.Left = ws.Cells(bas(n), 2).Left
            End If
        End If
    Next n
    On Error GoTo 0

End Sub


' ============================================================
'  KILAVUZ METNI  (bolum basina bir prosedur)
' ============================================================
Private Sub KBolumleriYaz()
    K01
    K02
    K03
    K04
    K05
    K06
    K07
    K08
    K17
    K09
    K10
    K11
    K12
    K13
    K14
    K18
    K15
    K16
End Sub


Private Sub KOperaYardimYaz()
    KBolum 1, ExcelMetni("", "Quick start", "D#emarrage rapide")
    KSatir "N", ExcelMetni("", "1. Load a saved set. Open and select the source and target workbooks and sheets. Select each panel to include, then Refresh.", _
                           "1. Chargez un ensemble enregistr#e. Ouvrez et s#electionnez les classeurs et feuilles source et cible. Incluez les panneaux voulus, puis Actualiser.")
    KSatir "N", ExcelMetni("", "2. Review the saved mapping. Use Map for new columns and confirm any suggestions you accept.", _
                           "2. Relisez la correspondance enregistr#ee. Utilisez Associer pour les nouvelles colonnes et confirmez les suggestions retenues.")
    KSatir "N", ExcelMetni("", "3. Run Preflight. Resolve blockers and review warnings and reconciliation before approving.", _
                           "3. Lancez le pr#econtr#ole. Corrigez les blocages et examinez les alertes et le rapprochement avant validation.")
    KSatir "N", ExcelMetni("", "4. Choose Transfer and confirm. Review the result and its reconciliation in the report.", _
                           "4. Choisissez Transf#erer et confirmez. Consultez le r#esultat et le rapprochement dans le rapport.")

    KBolum 2, ExcelMetni("", "Sets, panels and profiles", "Ensembles, panneaux et profils")
    KSatir "P", ExcelMetni("", "A panel pairs the current source and target. A profile holds reusable column mappings. A set brings one or more panel configurations together for a recurring transfer.", _
                           "Un panneau associe la source et la cible du mois. Un profil conserve les correspondances. Un ensemble regroupe un ou plusieurs panneaux pour un transfert r#ecurrent.")
    KSatir "P", ExcelMetni("", "Use the set library to review saved sets and import or export .rset.json. Resolve conflicts by reviewing the incoming version before replacing a set. Choose the current files after loading.", _
                           "Ouvrez la biblioth#bque pour consulter les ensembles et importer ou exporter les fichiers .rset.json. Examinez la version entrante avant de remplacer un ensemble. Choisissez les fichiers du mois apr#bs le chargement.")

    KBolum 3, ExcelMetni("", "Mapping, filters and fixed values", "Correspondances, filtres et valeurs fixes")
    KSatir "P", ExcelMetni("", "Open Advanced to see profiles, amount and date roles and more fixed-value rows. Use the destination column and value to supply data absent from the monthly file.", _
                           "Ouvrez Avanc#e pour voir les profils, les r#oles de montant et de date, et les valeurs fixes suppl#ementaires. Indiquez la colonne cible et la valeur absente du fichier mensuel.")
    KSatir "P", ExcelMetni("", "Filters accept exact values, alternatives separated by a comma, * and ? wildcards, comparisons such as >=100, and BOS / DOLU for empty or filled cells.", _
                           "Les filtres acceptent les valeurs exactes, les alternatives s#epar#ees par une virgule, les jokers * et ?, les comparaisons comme >=100 et BOS / DOLU pour les cellules vides ou remplies.")
    KSatir "P", ExcelMetni("", "To toggle inclusion or confirm a mapping suggestion, double-click its cell. Selected-column patching is in More, where supported. Review the affected columns and rows before approving.", _
                           "Double-cliquez sur la cellule pour basculer l'inclusion ou confirmer une suggestion. La correction des colonnes s#electionn#ees se trouve dans Plus, si disponible. V#erifiez les lignes et colonnes concern#ees.")

    KBolum 4, ExcelMetni("", "Controls and reconciliation", "Contr#oles et rapprochement")
    KSatir "P", ExcelMetni("", "Open Controls for K01-K30, their phase, result and evidence. Checks can run before transfer, during commit, or during audit. NOT_RUN means no current execution. NOT_APPLICABLE means a check does not apply.", _
                           "Ouvrez Contr#oles pour voir K01-K30, leur phase, leur r#esultat et les preuves. Les contr#oles interviennent avant l'#ecriture, #a la validation ou #a l'audit. NOT_RUN signifie sans ex#ecution actuelle. NOT_APPLICABLE indique un contr#ole non applicable.")
    KSatir "P", ExcelMetni("", "Review counts and amounts in the transfer result. Rerun Preflight after changing files, mappings, filters, sets or policy. The transfer checks the current evidence again before writing.", _
                           "V#erifiez les effectifs et montants du transfert. Relancez le pr#econtr#ole apr#bs un changement de fichiers, correspondances, filtres, ensemble ou politique. Le transfert rev#erifie les preuves avant l'#ecriture.")

    KBolum 5, ExcelMetni("", "Undo and recovery", "Annulation et r#ecup#eration")
    KSatir "P", ExcelMetni("", "Undo opens the confirmation for a recent safe transfer. If the target has changed or evidence is missing, keep the workbook and logs and contact the operator responsible for recovery.", _
                           "Annuler le transfert ouvre la confirmation d'une op#eration r#ecente et r#eversible. Si la cible a chang#e ou si une preuve manque, conservez les fichiers et journaux et contactez le responsable de la r#ecup#eration.")
    KSatir "D", ExcelMetni("", "If a write is incomplete or uncertain, stop and preserve the history and backups. Recovery uses those records to restore or verify the target.", _
                           "Si l'#ecriture est incompl#bte ou incertaine, arr#qtez et conservez l'historique et les sauvegardes. La r#ecup#eration s'appuie sur ces #el#ements pour restaurer ou v#erifier la cible.")

    KBolum 6, ExcelMetni("", "Analytics and manager review", "Analyses et suivi op#erationnel")
    KSatir "M", ExcelMetni("", "A1 data profile, A2 month-on-month, A3 segment breakdown, A4 claims development triangle, A5 reporting lag.", _
                           "A1 profil des donn#ees, A2 #evolution mensuelle, A3 ventilation par segment, A4 triangle de d#eveloppement, A5 d#elai de d#eclaration.")
    KSatir "M", ExcelMetni("", "A6 large losses, A7 transfer impact, A8 control trends, A9 frequency and severity.", _
                           "A6 sinistres graves, A7 impact du transfert, A8 tendances des contr#oles, A9 fr#equence et co#vt moyen.")
    KSatir "P", ExcelMetni("", "Use Audit for transfer counts, reconciliation outcomes and timings. Use the report and history to trace individual operations. A blank analytical value denotes missing evidence.", _
                           "Consultez Audit pour les volumes, les r#esultats de rapprochement et les dur#ees. Le rapport et l'historique retracent chaque op#eration. Une valeur d'analyse vide signale une donn#ee manquante.")

    KBolum 7, ExcelMetni("", "Shared use and support", "Utilisation partag#ee et assistance")
    KSatir "P", ExcelMetni("", "Use the approved workbook and paths in desktop Excel for Windows. Follow your organization's macro and installation policy. If the installation is read-only, busy or in maintenance, contact the installation operator before retrying.", _
                           "Utilisez le classeur et les chemins approuv#es dans Excel pour Windows. Suivez la politique interne sur les macros et l'installation. En lecture seule, en cas d'occupation ou de maintenance, contactez le responsable de l'installation.")
    KSatir "P", ExcelMetni("", "For support, record the edition and version, clock time, control code and last verified state. Use Diagnostics from More and share only the authorized, sanitized evidence.", _
                           "Pour l'assistance, relevez l'#edition, la version, l'heure, le code de contr#ole et le dernier #etat v#erifi#e. Utilisez Diagnostic dans Plus et transmettez uniquement les preuves anonymis#ees autoris#ees.")
    KSatir "I", ExcelMetni("", "Some Excel fields and existing technical messages are displayed in Turkish (TR). The stable worksheet names also stay in Turkish.", _
                           "Certains champs Excel et messages techniques existants sont affich#es en turc (TR). Les noms stables des feuilles restent en turc.")
End Sub


Private Sub K01()
    KBolum 1, "H#izl#i ba#slang#i#c"
    KSatir "N", "1  Varsa Set Y#ukle ile kay#itl#i seti a#c#in. Kaynak ve hedef dosya ile sayfalar#i se#cin, panelleri aktar#ima dahil edin ve Yenile'ye bas#in."
    KSatir "N", "2  Kay#itl#i e#slemeyi kontrol edin. Yeni s#utun varsa E#sle#stir'i kullan#in ve uygun #onerileri onaylay#in."
    KSatir "N", "3  #On Kontrol'#u #cal#i#st#ir#in. Kontroller'de engelleri giderin, uyar#ilar#i ve mutabakat#i inceleyin."
    KSatir "N", "4  Aktar'a bas#in ve onay ekran#in#i inceleyin. Sonucu ve sat#ir/tutar mutabakat#in#i Rapor'da kontrol edin."
    KSatir "I", "Geli#smi#s'i a#carak profili, tutar ve tarih rollerini ve sabit de#gerlerin devam#in#i g#orebilirsiniz. Geri Al, do#grulanm#i#s son aktar#im i#cin bir onay a#car."
End Sub


Private Sub K02()
    KBolum 2, "Kurulum, bak#im ve ilk a#c#il#i#s"
    KSatir "A", "Gerekenler"
    KSatir "M", "Windows masa#ust#u Excel'de kurulu ve onayl#i .xlsm dosyas#in#i a#c#in. Kurumun makro ve imza politikas#in#i uygulay#in."
    KSatir "M", "Kurulum veya y#ukseltmeyi yetkili operat#or yedek alarak yapar. Salt okunur, me#sgul veya bak#im durumunda i#slemi durdurun ve kurulum sorumlusuna ba#svurun."
    KSatir "A", "Dosyalar#i a#cman#in iki yolu"
    KSatir "M", "Kurum politikas#ina uygun olarak Excel'de a#ct#i#g#in#iz dosyay#i panel men#us#unden se#cin."
    KSatir "M", "Alternatif olarak Dosya h#ucresine yetkili dosyan#in tam yolunu girin ve Yenile'ye bas#in."
End Sub


Private Sub K03()
    KBolum 3, "Panel ekran#in#i tan#iyal#im"
    KSatir "A", "#Ust #serit"
    KSatir "T", "Birincil | 1 Yenile  #>  2 E#sle#stir  #>  3 #On Kontrol  #>  4 AKTAR. Yaln#iz S#IRADAK#I ad#im mavi dolguludur; bitenlerde " & ChrW(10003) & " vard#ir. K#isayol: Ctrl+Shift+1 ... 4 (yaln#iz bu kitap etkinken)."
    KSatir "T", "Di#ger | Panel se#cimi, panel ekleme/kald#irma, #oneri onay#i, profil kayd#i, se#cili s#utun yamas#i, mutabakat, Analiz, Denetim, Ayarlar ve Tan#i."
    KSatir "T", "Geri Al | En sa#gdaki d#u#gme. Etkilenen kay#itlar#i okuyun ve onaylay#in."
    KSatir "T", "HAZIRLIK | ""2 / 3 panel haz#ir #* 1 d#ikkatli"": aktar#ima dahil panellerin #ozeti; t#iklay#inca panel panel tablo."
    KSatir "T", "Bildirim #seridi | Son mesaj (" & ChrW(10003) & " / ! / " & ChrW(10005) & "); t#iklay#inca son 5 mesaj."
    KSatir "A", "#Cift t#iklama k#isayollar#i"
    KSatir "M", "Mor #ONER#I h#ucresine #cift t#iklay#in: #oneri hemen onaylan#ir."
    KSatir "M", "#I#SLEM h#ucresine #cift t#iklay#in: SE#C a#c#il#ir / kapan#ir (FORM#UL i#saretine dokunmaz)."
    KSatir "M", """Bu paneli aktar"" de#gerine #cift t#iklay#in: Evet / Hay#ir de#gi#sir, renk hemen d#oner."
    KSatir "M", "HEDEF HAR#ITASI'nda dolmayan bir s#utuna (#ozellikle k#irm#iz#i ""<< YES#IL, BO#STA"") #cift t#iklay#in: s#utun SAB#IT DE#GERLER'e eklenir ve DE#GER h#ucresine gidilir; yaln#izca de#geri yazars#in#iz."
    KSatir "A", "KONTROL NOKTALARI karnesi ve HAZIRLIK g#ostergesi"
    KSatir "P", "Kontroller d#u#gmesi, K01#-K30 i#cin #cal#i#sma faz#in#i, g#uncel sonucu ve kan#it#i a#car. Panel kart#i h#izl#i e#sleme ve veri uyar#ilar#in#i g#osterir."
    KSatir "P", "#On kontrol #seridi dahil olan panellerin g#uncel #on kontrol#un#u #ozetler. T#iklayarak her panelin neden bekledi#gini veya hangi sonucu incelemeniz gerekti#gini okuyun."
    KSatir "I", "#IPUCU: #Serit dondurulmu#stur; a#sa#g#i kayd#ir#inca kaybolmaz. Sa#ga kayd#ir#inca bir h#ucreye t#iklay#in, butonlar ekran#in soluna gelir."
    KSatir "A", "Panel blo#gu (her ayl#ik dosya i#cin bir blok, en fazla 10)"
    KSatir "T", "Bu paneli aktar | Evet (" & ChrW(9679) & ") olan paneller AKTAR'da s#irayla aktar#il#ir; Hay#ir (" & ChrW(9675) & ") paneller soluk g#or#un#ur ve alarm vermez."
    KSatir "T", "KAYNAK | Ayl#ik dosya, sayfa ve son sat#ir (bo#s = otomatik; alttaki toplam sat#ir#in#i d#i#sar#ida b#irakmak i#cin elle yaz#ilabilir)."
    KSatir "T", "HEDEF | Ana dosya, sayfa ve yaz#im ba#slang#ic#i (normal ayda ""Sayfan#in en alt#i"")."
    KSatir "T", "E#SLE#ST#IRME #* KONTROL | Profil, tutar s#utunu (mutabakat i#cin), hasar ve ihbar tarihi s#utunlar#i (tarih kontrol#u i#cin). Bo#ssa YEN#ILE ana dosyada TEK ve a#c#ik bir aday bulursa (TUTAR / HASAR+TAR#IH / #IHBAR+TAR#IH) kendisi se#cer; dolu de#gere dokunmaz, DURUM'da ""OTOMAT#IK SE#C#ILD#I"" yazar."
    KSatir "T", "v1.1 ayarlar#i | Anahtar s#utunu (hasar/dosya no, K9), K#ir#il#im s#utunu (bran#s/#sirket, K12 ve K13), Rapor d#onemi sonu (K10; bo#s = ge#cen ay sonu). Hasar no ve bran#s ad#i tek ve a#c#iksa YEN#ILE kendisi se#cer."
    KSatir "T", "SAB#IT DE#GERLER | Ayl#ik dosyada olmayan sabit bilgiler (RAPOR_DONEMI = 2026-09, KAYNAK = AXA ...)."
    KSatir "T", "DURUM | Panelin tek sat#irl#ik #ozeti: ka#c s#utun e#sle#sti, onay bekleyen #oneri, bo#s kalan ye#sil s#utun, tip uyu#smazl#i#g#i, profil notlar#i."
    KSatir "A", "E#sle#stirme tablosu (6 s#utun; yazd#i#g#in#iz s#utunlar yan yana, salt okunur harita en sa#gda)"
    KSatir "T", "KAYNAK S#UTUN | Ayl#ik dosyan#in s#utunlar#i (""C - Pol No"")."
    KSatir "T", "VER#I T#IP#I | Ayl#ik s#utunun tipi (TAR#IH, SAYI, MET#IN, KARI#SIK, BO#S; az#inl#ik varsa ""%85""). K#irm#iz#i ""TARIH <> SAYI"": ana dosyadaki s#utunla #celi#siyor."
    KSatir "T", "HEDEF S#UTUN | Yaz#ilaca#g#i ana dosya s#utunu (men#uden). Renk, ana dosyadaki ba#sl#ik rengidir; turuncu = onay bekleyen #oneri."
    KSatir "T", "F#ILTRE | Sadece bu ko#sula uyan sat#irlar aktar#il#ir (b#ol#um 6)."
    KSatir "T", "#I#SLEM | SE#C: Se#cili S#utun Yamas#i ve Geri Al kapsam#i. FORM#UL: s#utun form#ul olarak ta#s#in#ir."
    KSatir "T", "HEDEF HAR#ITASI | (salt okunur, en sa#gda) Ana dosyan#in b#ut#un s#utunlar#i kendi renkleriyle. [+] dolacak; ""<< YES#IL, BO#STA"" zorunlu s#utun e#sle#smemi#s (#cift t#iklay#in: sabit de#gere eklenir)."
    KSatir "I", "#IPUCU: Ba#sl#iklar#in (F#ILTRE, #I#SLEM, VER#I T#IP#I, HAR#ITA) #uzerine gelince k#isa a#c#iklama #c#ikar."
End Sub


Private Sub K04()
    KBolum 4, "Ayl#ik i#s ak#i#s#i ad#im ad#im"
    KSatir "P", "#Ornek: HAYAT ana dosyas#ina o ay#in ayl#ik dosyalar#in#in aktar#ilmas#i."
    KSatir "A", "1 #* HAZIRLA"
    KSatir "N", "1)  Ana dosyay#i ve o ay#in ayl#ik dosyalar#in#i a#c#in."
    KSatir "N", "2)  Set Y#ukle > HAYAT. Paneller hedef dosya, profil, sabit de#gerler ve di#ger ayarlar#iyla gelir."
    KSatir "N", "3)  Her panelde KAYNAK dosya ve sayfay#i se#cin (dosyay#i se#cince sayfa men#us#u hemen dolar)."
    KSatir "N", "4)  YEN#ILE. E#sle#stirmeler profilden gelir; her panelin DURUM sat#ir#ina bak#in."
    KSatir "A", "2 #* E#SLE#ST#IR & DO#GRULA"
    KSatir "N", "5)  Bo#s kalan s#utun varsa Otomatik E#sle#stir. Turuncu #onerinin #uzerine gelip en iyi 3 aday#i okuyun; do#gruysa sat#ir#i se#cip #Oneri Onayla, yanl#i#ssa HEDEF men#us#unden do#grusunu se#cin."
    KSatir "N", "6)  HEDEF HAR#ITASI'nda ""YES#IL, BO#STA"" kalmad#i#g#indan emin olun (gerekirse SAB#IT DE#GER ile doldurun)."
    KSatir "N", "7)  E#sle#stirmeyi de#gi#stirdiyseniz Profil Kaydet: profil bu ay#in s#utun adlar#in#i #o#grenir."
    KSatir "N", "8)  #On Kontrol: hi#cbir #sey yazmadan ka#c sat#ir aktar#ilaca#g#in#i, ENGEL ve D#IKKAT maddelerini, tarih sorunlar#in#i listeler."
    KSatir "A", "3 #* AKTAR & GER#I AL"
    KSatir "N", "9)  Aktar#ilacak panellerde ""Bu paneli aktar"" = Evet."
    KSatir "N", "10)  AKTAR. Her panelin onay ekran#in#i okuyun; biti#ste mutabakat #ozeti g#or#un#ur."
    KSatir "N", "11)  Uygulama hedefi ve denetim kayd#in#i kilit alt#inda kaydeder. Sonu#c ekran#inda aktar#ilan sat#ir ve tutar#i kontrol edin."
    KSatir "D", "Kay#it tamamlanmad#iysa veya kurtarma gerekiyorsa hedefi ve i#slem kan#itlar#in#i koruyun, kurulum sorumlusuna ba#svurun."
    KSatir "I", "#IPUCU: Ayn#i turdaki b#ut#un aktar#imlar tek bir ""parti"" numaras#i al#ir ve Geri Al ile birlikte geri al#inabilir."
End Sub


Private Sub K05()
    KBolum 5, "E#sle#stirme, #oneriler ve profiller"
    KSatir "A", "Otomatik E#sle#stir"
    KSatir "M", "1. tur: ad#i ayn#i olanlar (b#uy#uk/k#u#c#uk harf, T#urk#ce harf, bo#sluk ve noktalama fark#i yok say#il#ir). Ayn#i adl#i birden fazla s#utun varsa s#iras#i ayn#i olan e#sle#sir (2. ""Tutar"" #> 2. ""Tutar"")."
    KSatir "M", "Ad ayn#i ama veri tipi farkl#iysa (MET#IN #> SAYI) #ONER#I olur."
    KSatir "M", "2. tur: ad#i en az %70 benzeyenler #ONER#I olur; veri tipi kesin #celi#sen aday elenir. Notta en iyi 3 aday, benzerlik oran#i ve veri tipi yazar."
    KSatir "A", "#Oneri nas#il onaylan#ir?"
    KSatir "M", "Sat#ir(lar)#i se#cip #Oneri Onayla: yaln#izca se#cili #oneriler onaylan#ir."
    KSatir "M", "Hi#cbir #onerili sat#ir se#cili de#gilse #Oneri Onayla paneldeki b#ut#un #onerileri listeler ve onay ister."
    KSatir "M", "HEDEF h#ucresini men#uden yeniden se#cmek de onayd#ir."
    KSatir "A", "Profil (#sirket bazl#i e#sle#stirme haf#izas#i)"
    KSatir "M", "Profil Kaydet ayl#ik dosyan#in B#UT#UN s#utunlar#in#i saklar; bilerek e#sle#stirilmeyen s#utunlar da saklan#ir, b#oylece her ay sorulmaz."
    KSatir "M", "S#utunun ad#i de#gi#sir ve siz yine ayn#i hedefe e#slerseniz eski ad D#IGER ADLAR'a eklenir; gelecek ay iki ad da tan#in#ir."
    KSatir "M", "Bu ay dosyada olmayan eski e#sle#smeler silinmez, korunur."
    KSatir "M", "Profil uygulan#irken ad (veya di#ger ad) + s#ira birebir tutan s#utunlar do#grudan, ad#i de#gi#smi#s olabilecekler (benzer ad, ayn#i yer, ayn#i tip) #ONER#I olarak gelir."
End Sub


Private Sub K06()
    KBolum 6, "F#ILTRE yaz#im#i"
    KSatir "P", "F#ILTRE h#ucresi doluysa, o kaynak s#utunu ko#sula uyan sat#irlar aktar#il#ir. Birden fazla s#utunda filtre varsa HEPS#I sa#glanmal#id#ir. Men#u s#utundaki de#gerleri #onerir; elle de yaz#ilabilir."
    KSatir "K", "AXA                tam de#ger (b#uy#uk/k#u#c#uk harf ve T#urk#ce harf fark#i yok)"
    KSatir "K", "AXA, ALLIANZ       birden fazla de#ger (biri tutarsa yeter)"
    KSatir "K", "AX*   A?A          joker: * herhangi bir metin, ? tek karakter"
    KSatir "K", ">100   <=500   =0  say#i kar#s#ila#st#irma"
    KSatir "K", ">=01.01.2026       tarih kar#s#ila#st#irma"
    KSatir "K", "<>IPTAL            e#sit olmayan (birden fazla <> varsa hi#cbiri tutmamal#i)"
    KSatir "K", "BOS   DOLU         bo#s ya da dolu h#ucre"
    KSatir "I", "#IPUCU: De#gerin kendisi virg#ul i#ceriyorsa (""ALLIANZ, INC"") oldu#gu gibi yaz#in; s#utunda aynen varsa tek de#ger say#il#ir. Gerekirse ay#ira#c olarak ; kullan#in."
End Sub


Private Sub K07()
    KBolum 7, "Sabit de#gerler"
    KSatir "P", "Ayl#ik dosyada olmayan ama ana dosyada doldurulmas#i gereken s#utunlar i#cin (RAPOR_DONEMI, KAYNAK, DOSYA_TURU ...). Her aktar#ilan sat#ira ayn#i de#ger yaz#il#ir."
    KSatir "M", "Ba#sta tek sat#ir g#or#un#ur; s#utun ve de#ger dolunca alt#inda yeni sat#ir a#c#il#ir (en fazla 15). S#utunu silince sat#ir kalkar, alttakiler yukar#i kayar."
    KSatir "M", "DE#GER men#us#u ana dosyan#in o s#utununun son 50.000 sat#ir#indaki farkl#i de#gerleri listeler (say#ilar say#i, tarihler tarih olarak). Men#ude yoksa elle yaz#in."
    KSatir "M", "Sabit de#ger ile e#sle#stirilmi#s bir s#utun ayn#i hedefe gidemez (ENGEL). De#geri bo#s sabit sat#ir#i ENGEL'dir."
    KSatir "M", "Setler sabit de#gerleri de saklar."
End Sub


Private Sub K08()
    KBolum 8, "Aktar#im #oncesi kontroller: ENGEL, D#IKKAT, #On Kontrol"
    KSatir "A", "ENGEL: aktar#im yap#ilamaz, hi#cbir #sey yaz#ilmaz"
    KSatir "M", "Ana dosya salt okunur (ba#ska biri a#c#ik tutuyor)."
    KSatir "M", "E#sle#stirilmi#s bir s#utun dosyada yok ya da ayn#i adla birden fazla var."
    KSatir "M", "#Iki kaynak (ya da kaynak + sabit) ayn#i hedef s#utuna yaz#iyor."
    KSatir "M", "Sabit de#ger sat#ir#i eksik; Excel'in 1.048.576 sat#ir s#in#ir#i a#s#il#iyor."
    KSatir "A", "Altta toplam sat#ir#i var m#i?"
    KSatir "P", "S#utunlar#in #co#gu ayn#i sat#irda bitip birka#c#i daha a#sa#g#i iniyorsa ya da en altta bo#s sat#irla ayr#ilm#i#s k#u#c#uk bir b#ol#um varsa (genel toplam / not), ara#c o sat#irlar#in i#ceri#gini g#osterip sorar: EVET = temiz veriye kadar oku, HAYIR = hepsini oku, #IPTAL."
    KSatir "A", "D#IKKAT maddeleri (okuyup onaylars#in#iz, varsay#ilan d#u#gme Hay#ir)"
    KSatir "M", "Onaylanmam#i#s #oneri, veri tipi uyu#smazl#i#g#i, bo#s kalacak ye#sil s#utun, profille fark."
    KSatir "M", "Tarih bi#cimli h#ucrede ########## (ta#sma): o s#utunun tarihleri say#i olarak ta#s#in#ir."
    KSatir "M", "B#IC#IM KORUMASI: ba#staki s#if#ir, uzun numara gibi de#gerler metin olarak yaz#ilacak (b#ol#um 10)."
    KSatir "M", "KAYNAK TAR#IH KONTROL#U: hasar ve ihbar tarihi s#utunlar#i se#cildiyse, aktar#ilacak sat#irlarda ihbar tarihi hasardan #once olan, bo#s ya da tarihe #cevrilemeyen de#gerler (#ornek sat#ir numaralar#iyla)."
    KSatir "M", "M#ukerrer aktar#im: ayn#i ayl#ik dosya ayn#i ana dosyaya daha #once aktar#ilm#i#s ve geri al#inmam#i#s (#On Kontrol'de de g#or#un#ur)."
    KSatir "M", "ZORUNLU (YES#IL) SUTUNDA BO#S HUCRE: ye#sil s#utun e#sle#smi#s ama aktar#ilacak baz#i sat#irlarda de#ger bo#s (#ornek sat#ir numaralar#iyla)."
    KSatir "M", "TUTAR SUTUNU: say#i olmayan de#ger (""1.200 TL"", ""YOK"", hata), bo#s h#ucre ve eksi tutar say#is#i. Bunlar toplama girmedi#gi i#cin mutabakat ""TUTUYOR"" dese bile veri eksik olabilir."
    KSatir "M", "SAB#IT DE#GER T#IP#I UYU#SMAZ: #or. tarih s#utununa ""EYLUL"" gibi bir metin yaz#ilm#i#s."
    KSatir "A", "#On Kontrol"
    KSatir "P", "Bulundu#gunuz panel i#cin b#ut#un bu kontrolleri #cal#i#st#ir#ir ve tek ekranda raporlar; ana dosyaya da kaynak dosyaya da H#I#CB#IR #SEY yazmaz. v33'teki tarih kontrol d#u#gmelerinin yerini al#ir. Alttaki #s#upheli ""toplam"" sat#irlar#in#in i#ceri#gi de g#osterilir."
    KSatir "I", "#IPUCU: Ekrana s#i#gmayan maddeler ""... ve X madde daha"" olarak #ozetlenir; HER madde Rapor sayfas#inda ayr#i bir KONTROL sat#ir#ina k#isalt#ilmadan yaz#il#ir ve Rapor tek t#iklamayla a#c#ilabilir."
End Sub


Private Sub K09()
    KBolum 10, "Bi#cim korumas#i ve form#ul aktar#im#i"
    KSatir "P", "Excel h#ucreye yaz#ilan metni elle yaz#ilm#i#s gibi yorumlar: ""0004821"" 4821 olur, 16 haneli numara 1,23E+18 olur, ""=..."" form#ul olur. v34 bu metinleri oldu#gu gibi (metin olarak) yazar:"
    KSatir "M", "Ba#s#inda s#if#ir olan say#i gibi kodlar, 16 ve daha uzun haneli numaralar."
    KSatir "M", "= ile ba#slayan (ya da +, -, @ ile ba#slay#ip say#i olmayan) metinler."
    KSatir "M", "Ana dosyada MET#IN olan s#utuna giden say#i/tarih gibi metinler."
    KSatir "P", "Di#ger her #sey v33'teki gibi yaz#il#ir: say#i say#i, tarih tarih. Yeni sat#irlar, #ustteki sat#ir#in say#i bi#cimini (#or. 1.234,56 ya da gg.aa.yyyy) al#ir."
    KSatir "A", "Form#ul aktar#im#i (#I#SLEM = FORM#UL)"
    KSatir "P", "Form#ul#un g#oreli SATIR referanslar#i yeni sat#ira kayd#ir#il#ir, s#utun harfleri ayn#i kal#ir: kaynakta 5. sat#irdaki =B5*C5, ana dosyada 870005. sat#ira =B870005*C870005 olarak yaz#il#ir."
End Sub


Private Sub K10()
    KBolum 11, "Se#cili S#utun Yamas#i ve d#uzeltme"
    KSatir "P", "Bir aktar#imdan sonra yaln#izca bir ya da birka#c s#utunun yanl#i#s gitti#gini fark ettiyseniz t#um aktar#im#i geri alman#iz gerekmez."
    KSatir "N", "1)  E#sle#stirmeyi d#uzeltin; d#uzeltilecek s#utun(lar)da #I#SLEM = SE#C yap#in."
    KSatir "N", "2)  Se#cili S#utun Yamas#i. Yaz#im ba#slang#ic#i ""Sayfan#in en alt#i"" iken, se#cili s#utunlar bu ayl#ik dosyan#in SON AKT#IF aktar#im#in#in sat#irlar#ina UZER#INE yaz#il#ir."
    KSatir "N", "3)  #Uzerine yaz#ilan eski de#gerler gizli Yedek sayfas#ina al#in#ir; yamay#i Geri Al ile geri al#irsan#iz eski de#gerler geri gelir."
    KSatir "D", "D#IKKAT: Yama ayn#i filtre ve ayn#i son sat#irla okunan sat#ir say#is#i, son aktar#imdaki sat#ir say#is#iyla ayn#i olmal#id#ir; de#gilse ENGEL verir (sat#irlar kayard#i)."
    KSatir "A", "Di#ger d#uzeltme yollar#i"
    KSatir "M", "Geri Al ile aktar#im#i (ya da SE#C'li s#utunlar#i) geri al#in, yaz#im ba#slang#ic#in#i ""Geri al#inan aral#i#ga"" yap#in ve yeniden aktar#in: veri bo#salan yere yaz#il#ir. Yeni veri daha uzunsa ara#c sat#ir ekler ve Ge#cmi#s'i kayd#ir#ir."
    KSatir "M", """S#utunun kendi sonu"": her s#utun kendi son dolu h#ucresinin alt#ina yaz#il#ir (tek s#utun eklemek i#cin)."
End Sub


Private Sub K11()
    KBolum 12, "Geri Al"
    KSatir "P", "Son aktar#im#i, son partiyi (ayn#i AKTAR turundaki b#ut#un paneller) ya da yaln#izca SE#C i#saretli s#utunlar#i geri al#ir."
    KSatir "A", "#Iki a#samal#i ve g#uvenli"
    KSatir "M", "1. a#sama: geri al#inacak HER kay#it denetlenir: ana dosya a#c#ik m#i, salt okunur mu, s#utun ba#sl#i#g#i aktar#imdaki gibi mi. Tek bir sorun varsa hi#cbir h#ucre silinmez."
    KSatir "M", "Her aktar#imda yaz#ilan aral#i#g#in parmak izi saklan#ir. Hedef de#gi#smi#sse veya geri alma kan#it#i eksikse i#slem engellenir."
    KSatir "M", "2. a#sama: h#ucreler temizlenir; #uzerine yaz#ilm#i#s olanlar (yama) yedekten eski haline d#oner. Ge#cmi#s'te kay#itlar ""GER#I ALINDI"" olur."
    KSatir "D", "Yar#im kalm#i#s veya belirsiz yaz#im ayr#i bir kurtarma i#slemidir. Ana dosyay#i, Ge#cmi#s'i ve yedekleri koruyun ve yetkili operat#ore ba#svurun."
End Sub


Private Sub K12()
    KBolum 13, "Tutar mutabakat#i"
    KSatir "P", "Panelde ""Tutar s#utunu"" se#cildiyse her aktar#imdan sonra d#ort say#i kar#s#ila#st#ir#il#ir ve Rapor'a yaz#il#ir:"
    KSatir "T", "Kaynaktan okunan | Ayl#ik dosyada AKTARILAN sat#irlar#in toplam#i (metin olarak yaz#ilm#i#s say#ilar dahil)."
    KSatir "T", "Hedefe yaz#ilan | Ana dosyada yaz#ilan aral#i#g#in toplam#i."
    KSatir "T", "Hedef #onceki / yeni toplam | Ana dosyadaki tutar s#utununun aktar#imdan #onceki ve sonraki toplam#i. Art#i#s, yaz#ilan tutar kadar olmal#id#ir."
    KSatir "P", "Fark varsa sonucu ve Kontroller'deki son yaz#im durumunu inceleyin. Belirsiz durumda kay#itlar#i koruyun ve kurtarma sorumlusuna ba#svurun."
    KSatir "M", "Tutar Mutabakat#i butonu son AKT#IF PART#IN#IN (ayn#i AKTAR turundaki) HER panelini #SIMD#I yeniden kontrol eder ve tek tabloda g#osterir; bulundu#gunuz panel "">>"" ile i#saretlenir. Aktar#imdan sonra yap#ilan elle de#gi#siklikleri yakalar."
End Sub


Private Sub K13()
    KBolum 14, "Setler, Rapor ve di#ger sayfalar"
    KSatir "T", "Setler | Birden fazla panelin ayarlar#i tek isimle (#or. HAYAT): hedef dosya/sayfa, profil, sabit de#gerler, tutar/hasar/ihbar s#utunlar#i, yaz#im modu. Kaynak dosya ve son sat#ir saklanmaz (her ay de#gi#sir)."
    KSatir "T", "Rapor | #Insanlar i#cin olay g#unl#u#g#u: AKTARIM, D#IKKAT/UYARI kararlar#i, ENGEL, GER#I ALMA, KONTROL, MUTABAKAT, PROF#IL ve SET i#slemleri."
    KSatir "T", "Ge#cmi#s | Geri Al'#in defteri: her aktar#ilan s#utun i#cin bir sat#ir (parti, aktar#im no, aral#ik, durum, parmak izi, yedek). ELLE DE#G#I#ST#IRMEY#IN."
    KSatir "T", "Profiller | E#sle#stirme haf#izas#i."
    KSatir "T", "Denetim | Aktar#im say#is#i, etkin / geri al#inan i#slemler, sat#ir ve tutar, mutabakat oran#i ve s#ureler. Di#ger men#us#unden a#c#in."
    KSatir "T", "Kontroller | Etkin panelin K01#-K30 faz#i, sonucu ve kan#it#i. Rapor'daki olay sat#irlar#i ge#cmi#s uyar#ilara d#onmenizi sa#glar."
    KSatir "T", "Listeler1..10, Yedek | Gizli: a#c#il#ir men#u i#cerikleri ve #uzerine yaz#ilan eski de#gerler."
End Sub


Private Sub K14()
    KBolum 15, "Sorun giderme"
    KSatir "I", "#IPUCU: Her sorunda #once Tan#i'ya bas#in (Excel'i de normale d#ond#ur#ur), sonra Rapor'daki son sat#irlara bak#in."
    KSatir "T", "Butonlar g#or#unm#uyor | Bir h#ucreye t#iklay#in. H#al#a yoksa Alt+F8 > ButonlariYenile."
    KSatir "T", "Hi#cbir buton #cal#i#sm#iyor | Makrolar kapal#i olabilir (""#I#ceri#gi Etkinle#stir"")."
    KSatir "T", """Panel eski d#uzende"" uyar#is#i | Alt+F8 > SifirdanKur (i#cerik korunur)."
    KSatir "T", "Men#ude dosyam yok | Dosya a#c#ik m#i, Korumal#i G#or#un#um'de mi? D#uzenlemeyi etkinle#stirip YEN#ILE."
    KSatir "T", """Kaynak/hedef bulunamad#i"" | Dosya kapanm#i#s veya ad#i de#gi#smi#s. Men#uden yeniden se#cin, YEN#ILE."
    KSatir "T", "DURUM: PROF#IL BULUNAMADI | Profil silinmi#s veya ad#i de#gi#smi#s. Profil men#us#unden yeniden se#cin."
    KSatir "T", "Aktar#im ENGEL veriyor | #On Kontrol ile b#ut#un maddeleri g#or#un; #co#gu zaman YEN#ILE yeterlidir."
    KSatir "T", "Geri Al ""ba#sl#i#g#i de#gi#smi#s"" diyor | Ana dosyaya s#utun eklenmi#s veya silinmi#s. Hi#cbir #sey silinmedi; ana dosyay#i eski d#uzenine getirin."
    KSatir "T", "Geri Al parmak izi engeli | Ana dosyay#i ve Ge#cmi#s'i koruyun. Sonraki ad#im i#cin kurtarma sorumlusuna ba#svurun."
    KSatir "T", "Ana dosyada eski Kontrol filtresi kalm#i#s | v33'#un tarih kontrolleri ana dosyaya filtre b#irak#iyordu: Alt+F8 > KontrolTemizle."
    KSatir "T", "Excel ""Yan#it vermiyor"" | B#uy#uk dosyada normaldir, bekleyin. Durum #cubu#gu ilerlemeyi g#osterir."
End Sub


Private Sub K17()
    KBolum 9, "Kontroller (K01#-K30) ve veri kalitesi"
    KSatir "P", "Kontroller tablosu her kural#in g#uncel sonucunu ve kan#it#in#i g#osterir. #On kontrol, yaz#im ve denetim ayr#i fazlard#ir. NOT_RUN g#uncel bir #cal#i#sma yok demektir. NOT_APPLICABLE kontrol#un uygulanmad#i#g#in#i g#osterir."
    KSatir "T", "K1  Dosya, ba#sl#ik & hedef | Eri#sim, salt okunur, ana dosya kilidi (ba#ska kullan#ic#i yaz#iyor), ba#sl#ik yeri, iki kaynak ayn#i hedefe, onaylanmam#i#s #oneri, hedef aral#ik."
    KSatir "T", "K2  M#ukerrer aktar#im | Ayn#i dosya ad#i VEYA ayn#i i#cerik izi (sat#ir + tutar + anahtar CRC) bu ana dosyada etkin mi; dosya yeniden adland#ir#ilsa da yakalan#ir."
    KSatir "T", "K3  Son sat#ir & kuyruk | #Co#gunluk sat#ir#i ve bo#s sat#irla ayr#ilm#i#s toplam b#ol#um#u; i#ceri#gi #onizlenir."
    KSatir "T", "K4  Zorunlu s#utun | E#sle#smeyen zorunlu s#utun ve zorunlu s#utunda bo#s h#ucre (doluluk %). Zorunluluk Ayarlar'daki listeden, yoksa ye#sil ba#sl#iktan okunur."
    KSatir "T", "K5  Veri tipi & sabit de#ger | Tip #celi#skisi; tip tahmini ba#s, orta, son ve rastgele pencerelerden (tabakal#i #ornek)."
    KSatir "T", "K6  Bi#cim & kod korumas#i | Ba#staki s#if#ir, 16+ hane, form#ul gibi metin, ##### ta#smas#i, 2'den fazla ondal#ik hane."
    KSatir "T", "K7  Tutar & mutabakat | Ana tutar 4'l#u (kaynak = yaz#ilan, hedef de#gi#simi = yaz#ilan #- #uzerine yaz#ilan) + say#isal e#slenen s#utunlar (en fazla 8) + ADET (sat#ir ve say#isal h#ucre). Currency ile kesin; fark ENGEL."
    KSatir "T", "K8  Hasar / ihbar tarihi | #Ihbar < hasar, bo#s, bozuk, metin tarih."
    KSatir "T", "K9  Anahtar tekilli#gi | Anahtar (+tutar +hasar tarihi) tekrar#i D#IKKAT; t#um s#utunlar#i ayn#i sat#ir ENGEL (Ayarlar'dan D#IKKAT'e al#inabilir); #ornek ana dosyan#in son sat#irlar#inda aran#ir."
    KSatir "T", "K10 D#onem tutarl#il#i#g#i | D#onem sonundan sonraki tarih; makul aral#ik (1990 #- d#onem sonu + 12 ay) d#i#s#i tarih (tarih s#utununa girmi#s tutar gibi)."
    KSatir "T", "K11 Makull#uk | Ayn#i hedefe son 12 ay#a g#ore sat#ir ve tutar z-skoru (|z| > 3), b#uy#uk hasar listesi, Benford ilk hane sapmas#i (MAD > 0,015)."
    KSatir "T", "K12 #Sema & kod kaymas#i | Profil ve son aktar#ima g#ore yeni/kaybolan s#utun; k#ir#il#imda ana dosyada hi#c g#or#ulmemi#s ya da bu ay kaybolan kod."
    KSatir "T", "K13 Katmanl#i mutabakat | K#ir#il#im (bran#s) bazl#i adet ve tutar: yazd#iktan sonra ana dosyadan geri okunur, kaynakla kar#s#ila#st#ir#il#ir; fark ENGEL."
    KSatir "T", "K14 Kaynak b#ut#unl#u#g#u & soy | #On Kontrol'den sonra kaynak de#gi#stiyse AKTAR ENGEL (yeniden #On Kontrol); kaydedilmemi#s kaynak D#IKKAT; dosya yolu, boyut, zaman ve izler Rapor'a yaz#il#ir."
    KSatir "T", "K15#-K19 | Sat#ir hizas#i, i#slem haz#irl#i#g#i, paket uygunlu#gu, para birimi ve kesin say#i s#in#irlar#i."
    KSatir "T", "K20#-K25 | Referanslar, form#uller, d#onem verisi, tarih s#iras#i, yaz#ilan kay#itlar ve g#ozlem ufku."
    KSatir "T", "K26#-K30 | Kilit ve depolama, kapasite, politika, denetim kan#it#i ve yaz#im sonras#i disk do#grulamas#i."
    KSatir "A", "Veri kalitesi skoru (0#-100)"
    KSatir "P", "Taml#ik %30 (zorunlu ve kritik s#utunlarda dolu oran#i), ge#cerlilik %25 (say#i ve tarih ge#cerli oran#i), tekillik %20 (K9), makull#uk %15 (K11 z-skoru), mutabakat %10 (yaln#iz AKTAR). Uygulanamayan bile#senin a#g#irl#i#g#i di#gerlerine payla#st#ir#il#ir. Hedef Ayarlar'da (varsay#ilan 95)."
    KSatir "I", "#IPUCU: Denetim sayfas#i K1#-K14 i#cin adet ve ""bulgu / #cal#i#st#irma"" oran#in#i, s#ure#c metriklerini (ilk ge#ci#s verimi, ge#cersiz k#ilma, geri alma oran#i) ve varsay#ilandan farkl#i e#sikleri g#osterir."
End Sub


Private Sub K18()
    KBolum 15, "Analiz sayfas#i ve Ayarlar"
    KSatir "P", "Analiz, se#cilen kayna#g#in (panelin ayl#ik dosyas#i, ana dosyas#i ya da son partisi) YALNIZ istenen s#utunlar#in#i okur, gruplar, tablo + grafik + 3 maddelik yorum yazar."
    KSatir "T", "#Istek kart#i | #Sablon, Kaynak, Sat#ir boyutu, S#utun boyutu (iste#ge ba#gl#i, pivot), #Ol#c#u (Adet, Toplam, Ortalama, Min, Maks, Tekil, P50, P95), #Ol#c#u s#utunu, Filtre (Panel ile ayn#i s#oz dizimi), D#onem s#utunu ve aral#i#g#i."
    KSatir "T", "Haz#ir #sablonlar | A1 veri profili #* A2 ay-ay (z-skor) #* A3 k#ir#il#im x #sirket #* A4 hasar geli#sim #u#cgeni ve zincir merdiven fakt#orleri #* A5 ihbar gecikmesi #* A6 b#uy#uk hasar Top-20 #* A7 aktar#im etkisi #* A8 kontrol noktas#i trendi #* A9 frekans / #siddet ayr#i#s#im#i."
    KSatir "M", "#Sablon se#cmek kart#i panel ayarlar#indan doldurur (tutar, hasar tarihi, k#ir#il#im); de#gi#stirip #Sablon kaydet ile kendi #sablonunuzu saklay#in."
    KSatir "M", "Tarih tipli boyut ay ay (yyyy-aa) gruplan#ir. #Cok fazla farkl#i de#gerde (Ayarlar: ANALIZ_GRUP) s#iralama tabanl#i gruplamaya ge#cilir."
    KSatir "D", "A4 bir veri kontrol arac#id#ir; kuyruk fakt#or#u varsay#ilmaz, rezerv tahmini akt#uerin yarg#is#in#i gerektirir."
    KSatir "A", "Ayarlar sayfas#i"
    KSatir "M", "T#um e#sikler (z-skor, b#uy#uk hasar, makul tarih aral#i#g#i, Benford, yedek saklama, kilit s#uresi, mutabakat tolerans#i ...) DE#GER s#utununda d#uzenlenir; bo#s = varsay#ilan. Farkl#i olanlar Denetim'de listelenir."
    KSatir "M", "ZORUNLU S#UTUNLAR: bir ana dosya sayfas#i i#cin s#utun ba#sl#iklar#i girilirse zorunluluk renge de#gil bu listeye g#ore belirlenir."
End Sub


Private Sub K15()
    KBolum 16, "Alt#in kurallar ve s#in#irl#il#iklar"
    KSatir "N", "1)  Aktar#im sonucunu ve mutabakat#i inceleyin. Uyar#i veya eksik do#grulama varsa i#slem kan#it#in#i koruyun."
    KSatir "N", "2)  Ge#cmi#s, Rapor ve Profiller sayfalar#in#i elle d#uzenlemeyin."
    KSatir "N", "3)  Normal ayl#ik aktar#imda yaz#im ba#slang#ic#i ""Sayfan#in en alt#i"" olmal#id#ir."
    KSatir "N", "4)  Onay ekran#in#i okumadan ""Evet"" demeyin. D#IKKAT maddeleri aktar#im#i durdurmaz; siz durdurursunuz."
    KSatir "N", "5)  Ana dosya kilitliyse bekleyin. Durum belirsizse kilit veya kurtarma dosyalar#in#i silmeden yetkili operat#ore ba#svurun."
    KSatir "A", "S#in#irl#il#iklar"
    KSatir "M", "Ba#sl#iklar 1. sat#irda, veri 2. sat#irdan itibaren olmal#id#ir."
    KSatir "M", "En fazla 10 panel ve panel ba#s#ina 15 sabit de#ger. S#utun kapasitesi i#cin #On Kontrol'#un sonucunu inceleyin."
    KSatir "M", "Veri tipi tahmini 400 sat#irl#ik tabakal#i #orne#ge (ba#s, orta, son, rastgele), filtre men#us#u ilk 10.000 sat#ira bakar (filtre yine b#ut#un sat#irlara uygulan#ir)."
    KSatir "M", "Zorunlu s#utun Ayarlar'daki listeden; liste yoksa ye#sil ba#sl#ik renginden (G > R+12 ve G > B+12) okunur."
    KSatir "M", "Aktar#im i#cin desteklenen yaz#ilabilir bir konum ve kilit gerekir. Excel'in Ctrl+Z k#isayolu yerine Geri Al'#i kullan#in."
    KSatir "M", "Rapor, Ge#cmi#s ve yedekleri kurumun eri#sim ve saklama politikas#ina g#ore koruyun."
End Sub


Private Sub K16()
    KBolum 17, "Destek ve devir"
    KSatir "P", "Destek i#cin s#ur#um, saat, panel ve kontrol kodunu iletin. Rapor ve Tan#i kay#itlar#in#i yetkili kanallardan, hassas bilgiler ay#iklanm#i#s olarak payla#s#in."
    KSatir "P", "Yetkili operat#or kurulum, bak#im ve kurtarma ad#imlar#i i#cin ekip devir belgelerini kullan#ir. Geli#stirme ve kaynak derleme bilgileri ayr#i m#uhendislik k#ilavuzundad#ir."
End Sub



