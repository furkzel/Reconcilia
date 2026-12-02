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
    Dim tol As Double, kilitDk As Long, yedekP As Long
    tol = Esik(ekMutabakatTolerans)
    kilitDk = CLng(Esik(ekKilitDakika))
    yedekP = CLng(Esik(ekYedekParti))
    If tol < 0 Or tol > 0.01 Then
        sebep = "K7_TOLERANS sinir disi ([0, 0.01]): " & tol & " (K28)."
        K28PolitikaSinirKontrol = False
        Exit Function
    End If
    If kilitDk < 1 Then
        sebep = "KILIT_DAKIKA en az 1 dakika olmalidir (K28)."
        K28PolitikaSinirKontrol = False
        Exit Function
    End If
    If yedekP < 1 Then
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
