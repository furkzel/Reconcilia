Attribute VB_Name = "M19_Kripto"
Option Explicit
Option Private Module

' ============================================================
' RECONCILIA v2.0  -  M19_Kripto
' Pure-VBA RFC 6234 SHA-256, R2-CELL-v1 canonical encoding,
' UUIDv4 generation, and persistent Workbook GUID management.
' ============================================================

Private m_K(0 To 63) As Long
Private m_KReady As Boolean


Private Sub InitK()
    If m_KReady Then Exit Sub
    m_K(0) = &H428A2F98: m_K(1) = &H71374491: m_K(2) = &HB5C0FBCF: m_K(3) = &HE9B5DBA5
    m_K(4) = &H3956C25B: m_K(5) = &H59F111F1: m_K(6) = &H923F82A4: m_K(7) = &HAB1C5ED5
    m_K(8) = &HD807AA98: m_K(9) = &H12835B01: m_K(10) = &H243185BE: m_K(11) = &H550C7DC3
    m_K(12) = &H72BE5D74: m_K(13) = &H80DEB1FE: m_K(14) = &H9BDC06A7: m_K(15) = &HC19BF174
    m_K(16) = &HE49B69C1: m_K(17) = &HEFBE4786: m_K(18) = &HFC19DC6: m_K(19) = &H240CA1CC
    m_K(20) = &H2DE92C6F: m_K(21) = &H4A7484AA: m_K(22) = &H5CB0A9DC: m_K(23) = &H76F988DA
    m_K(24) = &H983E5152: m_K(25) = &HA831C66D: m_K(26) = &HB00327C8: m_K(27) = &HBF597FC7
    m_K(28) = &HC6E00BF3: m_K(29) = &HD5A79147: m_K(30) = &H6CA6351: m_K(31) = &H14292967
    m_K(32) = &H27B70A85: m_K(33) = &H2E1B2138: m_K(34) = &H4D2C6DFC: m_K(35) = &H53380D13
    m_K(36) = &H650A7354: m_K(37) = &H766A0ABB: m_K(38) = &H81C2C92E: m_K(39) = &H92722C85
    m_K(40) = &HA2BFE8A1: m_K(41) = &HA81A664B: m_K(42) = &HC24B8B70: m_K(43) = &HC76C51A3
    m_K(44) = &HD192E819: m_K(45) = &HD6990624: m_K(46) = &HF40E3585: m_K(47) = &H106AA070
    m_K(48) = &H19A4C116: m_K(49) = &H1E376C08: m_K(50) = &H2748774C: m_K(51) = &H34B0BCB5
    m_K(52) = &H391C0CB3: m_K(53) = &H4ED8AA4A: m_K(54) = &H5B9CCA4F: m_K(55) = &H682E6FF3
    m_K(56) = &H748F82EE: m_K(57) = &H78A5636F: m_K(58) = &H84C87814: m_K(59) = &H8CC70208
    m_K(60) = &H90BEFFFA: m_K(61) = &HA4506CEB: m_K(62) = &HBEF9A3F7: m_K(63) = &HC67178F2
    m_KReady = True
End Sub


Private Function U32ToD(ByVal x As Long) As Double
    If x < 0 Then U32ToD = CDbl(x) + 4294967296# Else U32ToD = CDbl(x)
End Function


Private Function DToU32(ByVal d As Double) As Long
    Dim r As Double
    r = d - Fix(d / 4294967296#) * 4294967296#
    If r < 0 Then r = r + 4294967296#
    If r >= 2147483648# Then DToU32 = CLng(r - 4294967296#) Else DToU32 = CLng(r)
End Function


Private Function Add32(ByVal a As Long, ByVal b As Long) As Long
    Add32 = DToU32(U32ToD(a) + U32ToD(b))
End Function


Private Function Shr32(ByVal x As Long, ByVal n As Long) As Long
    If n <= 0 Then
        Shr32 = x
    ElseIf n >= 32 Then
        Shr32 = 0
    Else
        Shr32 = DToU32(Fix(U32ToD(x) / (2# ^ n)))
    End If
End Function


Private Function Shl32(ByVal x As Long, ByVal n As Long) As Long
    Dim p As Double, u As Double
    If n <= 0 Then
        Shl32 = x
    ElseIf n >= 32 Then
        Shl32 = 0
    Else
        p = 2# ^ (32 - n)
        u = U32ToD(x)
        u = u - Fix(u / p) * p
        Shl32 = DToU32(u * (2# ^ n))
    End If
End Function


Private Function Rotr32(ByVal x As Long, ByVal n As Long) As Long
    Rotr32 = Shr32(x, n) Or Shl32(x, 32 - n)
End Function


Public Function Utf8Bytes(ByVal s As String) As Byte()
    Dim out() As Byte
    Dim cap As Long, n As Long, i As Long, L As Long
    Dim cp As Long, lo As Long

    L = Len(s)
    If L = 0 Then
        ReDim out(0 To 0)
        Utf8Bytes = out
        Exit Function
    End If

    cap = L * 4
    ReDim out(0 To cap - 1)
    n = 0
    i = 1
    Do While i <= L
        cp = AscW(Mid$(s, i, 1))
        If cp < 0 Then cp = cp + 65536
        If cp >= &HD800& And cp <= &HDBFF& And i < L Then
            lo = AscW(Mid$(s, i + 1, 1))
            If lo < 0 Then lo = lo + 65536
            If lo >= &HDC00& And lo <= &HDFFF& Then
                cp = &H10000 + ((cp - &HD800&) * 1024&) + (lo - &HDC00&)
                i = i + 1
            End If
        End If
        If cp < &H80& Then
            out(n) = CByte(cp): n = n + 1
        ElseIf cp < &H800& Then
            out(n) = CByte(&HC0& Or (cp \ 64&)): n = n + 1
            out(n) = CByte(&H80& Or (cp And &H3F&)): n = n + 1
        ElseIf cp < &H10000 Then
            out(n) = CByte(&HE0& Or (cp \ 4096&)): n = n + 1
            out(n) = CByte(&H80& Or ((cp \ 64&) And &H3F&)): n = n + 1
            out(n) = CByte(&H80& Or (cp And &H3F&)): n = n + 1
        Else
            out(n) = CByte(&HF0& Or (cp \ 262144)): n = n + 1
            out(n) = CByte(&H80& Or ((cp \ 4096&) And &H3F&)): n = n + 1
            out(n) = CByte(&H80& Or ((cp \ 64&) And &H3F&)): n = n + 1
            out(n) = CByte(&H80& Or (cp And &H3F&)): n = n + 1
        End If
        i = i + 1
    Loop
    If n = 0 Then
        ReDim out(0 To 0)
    Else
        ReDim Preserve out(0 To n - 1)
    End If
    Utf8Bytes = out
End Function


Public Function Utf8ByteLen(ByVal s As String) As Long
    Dim b() As Byte
    If Len(s) = 0 Then
        Utf8ByteLen = 0
        Exit Function
    End If
    b = Utf8Bytes(s)
    Utf8ByteLen = UBound(b) - LBound(b) + 1
End Function


Public Function Sha256Bytes(ByRef data() As Byte, ByVal byteLen As Long) As String
    Dim h(0 To 7) As Long
    Dim w(0 To 63) As Long
    Dim padded() As Byte
    Dim totalLen As Long, blocks As Long, bIdx As Long, base As Long, i As Long
    Dim a As Long, b As Long, c As Long, d As Long, e As Long, f As Long, g As Long, hh As Long
    Dim s0 As Long, s1 As Long, ch As Long, temp1 As Long, temp2 As Long, maj As Long
    Dim bitLenHi As Long, bitLenLo As Long, bitLenD As Double
    Dim res As String

    InitK
    h(0) = &H6A09E667: h(1) = &HBB67AE85: h(2) = &H3C6EF372: h(3) = &HA54FF53A
    h(4) = &H510E527F: h(5) = &H9B05688C: h(6) = &H1F83D9AB: h(7) = &H5BE0CD19

    blocks = (byteLen + 9 + 63) \ 64
    totalLen = blocks * 64
    ReDim padded(0 To totalLen - 1)
    For i = 0 To byteLen - 1
        padded(i) = data(i)
    Next i
    padded(byteLen) = &H80

    bitLenD = CDbl(byteLen) * 8#
    bitLenHi = DToU32(Fix(bitLenD / 4294967296#))
    bitLenLo = DToU32(bitLenD)
    padded(totalLen - 8) = CByte(Shr32(bitLenHi, 24) And &HFF&)
    padded(totalLen - 7) = CByte(Shr32(bitLenHi, 16) And &HFF&)
    padded(totalLen - 6) = CByte(Shr32(bitLenHi, 8) And &HFF&)
    padded(totalLen - 5) = CByte(bitLenHi And &HFF&)
    padded(totalLen - 4) = CByte(Shr32(bitLenLo, 24) And &HFF&)
    padded(totalLen - 3) = CByte(Shr32(bitLenLo, 16) And &HFF&)
    padded(totalLen - 2) = CByte(Shr32(bitLenLo, 8) And &HFF&)
    padded(totalLen - 1) = CByte(bitLenLo And &HFF&)

    For bIdx = 0 To blocks - 1
        base = bIdx * 64
        For i = 0 To 15
            w(i) = Shl32(CLng(padded(base + i * 4)), 24) Or _
                   Shl32(CLng(padded(base + i * 4 + 1)), 16) Or _
                   Shl32(CLng(padded(base + i * 4 + 2)), 8) Or _
                   CLng(padded(base + i * 4 + 3))
        Next i
        For i = 16 To 63
            s0 = Rotr32(w(i - 15), 7) Xor Rotr32(w(i - 15), 18) Xor Shr32(w(i - 15), 3)
            s1 = Rotr32(w(i - 2), 17) Xor Rotr32(w(i - 2), 19) Xor Shr32(w(i - 2), 10)
            w(i) = Add32(Add32(w(i - 16), s0), Add32(w(i - 7), s1))
        Next i

        a = h(0): b = h(1): c = h(2): d = h(3)
        e = h(4): f = h(5): g = h(6): hh = h(7)

        For i = 0 To 63
            s1 = Rotr32(e, 6) Xor Rotr32(e, 11) Xor Rotr32(e, 25)
            ch = (e And f) Xor ((Not e) And g)
            temp1 = Add32(Add32(Add32(hh, s1), ch), Add32(m_K(i), w(i)))
            s0 = Rotr32(a, 2) Xor Rotr32(a, 13) Xor Rotr32(a, 22)
            maj = (a And b) Xor (a And c) Xor (b And c)
            temp2 = Add32(s0, maj)

            hh = g
            g = f
            f = e
            e = Add32(d, temp1)
            d = c
            c = b
            b = a
            a = Add32(temp1, temp2)
        Next i

        h(0) = Add32(h(0), a): h(1) = Add32(h(1), b): h(2) = Add32(h(2), c): h(3) = Add32(h(3), d)
        h(4) = Add32(h(4), e): h(5) = Add32(h(5), f): h(6) = Add32(h(6), g): h(7) = Add32(h(7), hh)
    Next bIdx

    res = ""
    For i = 0 To 7
        res = res & LCase$(Right$("00000000" & Hex$(h(i)), 8))
    Next i
    Sha256Bytes = res
End Function


Public Function Sha256Utf8(ByVal text As String) As String
    Dim b() As Byte
    If Len(text) = 0 Then
        ReDim b(0 To 0)
        Sha256Utf8 = Sha256Bytes(b, 0)
    Else
        b = Utf8Bytes(text)
        Sha256Utf8 = Sha256Bytes(b, UBound(b) - LBound(b) + 1)
    End If
End Function


Private Function ExcelErrorToken(ByVal x As Variant) As String
    Dim code As Long
    On Error Resume Next
    code = CLng(x)
    On Error GoTo 0
    Select Case code
        Case 2000: ExcelErrorToken = "#NULL!"
        Case 2007: ExcelErrorToken = "#DIV/0!"
        Case 2015: ExcelErrorToken = "#VALUE!"
        Case 2023: ExcelErrorToken = "#REF!"
        Case 2029: ExcelErrorToken = "#NAME?"
        Case 2036: ExcelErrorToken = "#NUM!"
        Case 2042: ExcelErrorToken = "#N/A"
        Case Else: ExcelErrorToken = "#ERROR!"
    End Select
End Function


Public Function SayiKanonikMetin(ByVal x As Variant) As String
    Dim d As Variant
    Dim s As String
    Dim p As Long

    On Error GoTo DblFallback
    d = CDec(x)
    GoTo FormatVal
DblFallback:
    d = CDbl(x)
FormatVal:
    On Error GoTo 0
    If d = 0 Then
        SayiKanonikMetin = "0"
        Exit Function
    End If
    s = Trim$(Str$(d))
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    p = InStr(s, ".")
    If p > 0 And InStr(s, "E") = 0 And InStr(s, "e") = 0 Then
        Do While Right$(s, 1) = "0"
            s = Left$(s, Len(s) - 1)
        Loop
        If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    End If
    If s = "-0" Or s = "" Then s = "0"
    SayiKanonikMetin = s
End Function


Public Function HucreKodlaR2(ByVal x As Variant, Optional ByVal formulMu As Boolean = False) As String
    Dim s As String
    Dim dt As Date

    If formulMu And VarType(x) = vbString Then
        s = CStr(x)
        HucreKodlaR2 = "F:" & Utf8ByteLen(s) & ":" & s
        Exit Function
    End If

    If IsEmpty(x) Or IsNull(x) Then
        HucreKodlaR2 = "E:"
    ElseIf IsError(x) Then
        HucreKodlaR2 = "X:" & ExcelErrorToken(x)
    ElseIf VarType(x) = vbBoolean Then
        HucreKodlaR2 = IIf(CBool(x), "B:1", "B:0")
    ElseIf VarType(x) = vbDate Then
        dt = CDate(x)
        If Hour(dt) = 0 And Minute(dt) = 0 And Second(dt) = 0 Then
            HucreKodlaR2 = "D:" & Format$(dt, "yyyy-mm-dd")
        Else
            HucreKodlaR2 = "D:" & Format$(dt, "yyyy-mm-dd") & "T" & Format$(dt, "hh:nn:ss")
        End If
    Else
        Select Case VarType(x)
            Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte
                HucreKodlaR2 = "N:" & SayiKanonikMetin(x)
            Case Else
                s = CStr(x)
                HucreKodlaR2 = "T:" & Utf8ByteLen(s) & ":" & s
        End Select
    End If
End Function


Public Function AralikSha256(ByVal ws As Worksheet, ByVal sutun As Long, ByVal ilk As Long, _
                             ByVal son As Long, ByVal formulMu As Boolean) As String
    Dim rng As Range
    Dim v As Variant, x As Variant
    Dim i As Long
    Dim parca() As String
    Dim birlesik As String

    On Error GoTo Hata
    If son < ilk Then
        AralikSha256 = "?"
        Exit Function
    End If
    Set rng = ws.Range(ws.Cells(ilk, sutun), ws.Cells(son, sutun))
    If formulMu Then
        v = rng.FormulaR1C1
    Else
        v = rng.Value
    End If
    If Not IsArray(v) Then
        x = v
        ReDim v(1 To 1, 1 To 1)
        v(1, 1) = x
    End If

    ReDim parca(1 To UBound(v, 1))
    For i = 1 To UBound(v, 1)
        parca(i) = HucreKodlaR2(v(i, 1), formulMu)
    Next i
    birlesik = Join(parca, vbLf)
    AralikSha256 = IIf(formulMu, "F;", "V;") & "SHA256=" & Sha256Utf8(birlesik)
    Exit Function
Hata:
    AralikSha256 = "?"
End Function


Public Function YeniGuid() As String
    Dim b(0 To 15) As Long
    Dim i As Long
    Randomize Timer
    For i = 0 To 15
        b(i) = Int(Rnd() * 256)
    Next i
    b(6) = (b(6) And &HF&) Or &H40&
    b(8) = (b(8) And &H3F&) Or &H80&
    YeniGuid = LCase$( _
        Right$("0" & Hex$(b(0)), 2) & Right$("0" & Hex$(b(1)), 2) & Right$("0" & Hex$(b(2)), 2) & Right$("0" & Hex$(b(3)), 2) & "-" & _
        Right$("0" & Hex$(b(4)), 2) & Right$("0" & Hex$(b(5)), 2) & "-" & _
        Right$("0" & Hex$(b(6)), 2) & Right$("0" & Hex$(b(7)), 2) & "-" & _
        Right$("0" & Hex$(b(8)), 2) & Right$("0" & Hex$(b(9)), 2) & "-" & _
        Right$("0" & Hex$(b(10)), 2) & Right$("0" & Hex$(b(11)), 2) & Right$("0" & Hex$(b(12)), 2) & _
        Right$("0" & Hex$(b(13)), 2) & Right$("0" & Hex$(b(14)), 2) & Right$("0" & Hex$(b(15)), 2))
End Function


Public Function WorkbookGuidOkuVeyaYaz(ByVal wb As Workbook, Optional ByVal saltOkunur As Boolean = True) As String
    Dim props As Object
    Dim p As Object
    Dim guid As String

    On Error Resume Next
    Set props = wb.CustomDocumentProperties
    For Each p In props
        If LCase$(CStr(p.Name)) = "reconciliaworkbookid" Then
            guid = Trim$(CStr(p.Value))
            Exit For
        End If
    Next p
    If guid = "" Then
        guid = YeniGuid()
        If Not saltOkunur And Not wb.ReadOnly Then
            props.Add Name:="ReconciliaWorkbookId", LinkToContent:=False, Type:=4, Value:=guid
        End If
    End If
    On Error GoTo 0
    WorkbookGuidOkuVeyaYaz = guid
End Function
