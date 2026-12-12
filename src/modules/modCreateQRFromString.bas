Attribute VB_Name = "modCreateQRFromString"
Option Explicit

'###############################################################################
' Muc dich:    Create QR code using VBA only. No external references or APIs.
'              Works in Access, Excel, Word, PowerPoint - 32-bit and 64-bit Office.
' Tac gia:     Claude AI
' Ngay:        2026-11-11
'               - BMP output: 1-bit (default, smallest), 8-bit or 24-bit
'               - Custom foreground / background colours, configurable quiet zone
'               - Optional UTF-8 ECI header (ECI 26) for non-ASCII text
'               - Faster BMP writer (builds one pixel line per module row, then copies it)
'###############################################################################
'
' SU DUNG:
'   CreateQRCode "Hello", "C:\Temp\qr.bmp"                       ' 1-bit, level M
'   CreateQRCode "Xin chao", "C:\Temp\qr.bmp", 10, "Q", 1, True  ' with UTF-8 ECI
'   CreateQRCode "ABC", "C:\Temp\qr.bmp", 8, "M", 24, False, RGB(0, 0, 128), vbWhite, 4
'
' BitDepth (all three look identical - a QR code only has 2 colours):
'   1  = monochrome, smallest file (~35 KB for version 10 at 8 px/module). Default.
'   8  = 256-colour palette, ~8x larger. Use if a program refuses 1-bit BMPs.
'   24 = true colour, ~24x larger. Maximum compatibility.
'
' UseEci: when True AND the text contains non-ASCII characters (e.g. Vietnamese
'   diacritics), an ECI 26 (UTF-8) header is added so strict scanners decode the
'   text as UTF-8. Costs 12 bits. Pure ASCII text never gets an ECI header.
'   Khong bât ECI trong ma thanh toan vi noi dung chu yeu khong dau tieng Viet.
'
' Capacity (version 10, bytes, without ECI): L=271, M=213, Q=151, H=119.
' Vietnamese characters with diacritics take 2-3 bytes each in UTF-8.

' EcLevel (Muc sua loi): "L", "M", "Q" or "H". Mac dinh nen dung muc "M" - 213 ky tu.
' Muc càng cao thì càng nhieu cho dành cho du lieu du phòng, nên càng ít cho cho noi dung.
' --------------------------------------------------------------------------------------------


Private mSize As Long
Private mMod() As Byte            ' mMod(row, col): 1 = dark
Private mFunc() As Boolean        ' True = function pattern, not data
Private mExp(0 To 511) As Long
Private mLog(0 To 255) As Long
Private mGfReady As Boolean
Private mBuf() As Byte
Private mBitLen As Long

' Creates a QR code as a BMP file. EcLevel: "L", "M", "Q" or "H".
Public Function CreateQRCode(ByVal strText As String, ByVal FilePath As String, _
        Optional ByVal ModuleSize As Long = 8, Optional ByVal EcLevel As String = "M", _
        Optional ByVal bitDepth As Long = 1, Optional ByVal UseEci As Boolean = False, _
        Optional ByVal foreColor As Long = &H0&, Optional ByVal backColor As Long = &HFFFFFF, _
        Optional ByVal QuietZone As Long = 4) As Boolean
    
    Dim data() As Byte, dataLen As Long, addEci As Boolean, hdrBits As Long
    Dim lvl As Long, ver As Long, ccBits As Long
    Dim ecPer As Long, n1 As Long, d1 As Long, n2 As Long, d2 As Long
    Dim totalData As Long, capBits As Long, t As Long, padByte As Long
    Dim blocks As Long, b As Long, i As Long, k As Long, f As Long, pos As Long
    Dim maxD As Long, finalLen As Long
    Dim blkStart() As Long, blkLen() As Long, ecAll() As Byte
    Dim gen() As Long, rm() As Long, res() As Byte
    Dim m As Long, best As Long, bestPen As Long, pen As Long

    If Len(strText) = 0 Then Err.Raise vbObjectError + 1000, "CreateQRCode", "Text is empty."
    If bitDepth <> 1 And bitDepth <> 8 And bitDepth <> 24 Then _
        Err.Raise vbObjectError + 1002, "CreateQRCode", "BitDepth must be 1, 8 or 24."
    If ModuleSize < 1 Then ModuleSize = 1
    If QuietZone < 0 Then QuietZone = 0
    lvl = InStr("LMQH", UCase$(Left$(EcLevel & "M", 1))) - 1
    If lvl < 0 Then lvl = 1

    GfInit
    data = ToUtf8(strText)
    dataLen = UBound(data) + 1

    ' ECI only makes sense when the text is not pure ASCII
    If UseEci Then
        For i = 0 To dataLen - 1
            If data(i) >= &H80 Then addEci = True: Exit For
        Next i
    End If
    If addEci Then hdrBits = 12 Else hdrBits = 0   ' ECI mode (4) + designator (8)

    ' Pick smallest version that fits
    For ver = 1 To 10
        GetBlockInfo ver, lvl, ecPer, n1, d1, n2, d2
        capBits = (n1 * d1 + n2 * d2) * 8
        If ver <= 9 Then ccBits = 8 Else ccBits = 16
        If hdrBits + 4 + ccBits + dataLen * 8 <= capBits Then Exit For
    Next ver
    If ver > 10 Then Err.Raise vbObjectError + 1001, "CreateQRCode", _
        "Text too long (" & dataLen & " bytes UTF-8) for error-correction level " & _
        Mid$("LMQH", lvl + 1, 1) & "."

    ' Build data codewords
    totalData = n1 * d1 + n2 * d2
    capBits = totalData * 8
    ReDim mBuf(0 To totalData - 1)
    mBitLen = 0
    If addEci Then
        AppendBits 7, 4             ' ECI mode
        AppendBits 26, 8            ' ECI 26 = UTF-8
    End If
    AppendBits 4, 4                 ' byte mode
    AppendBits dataLen, ccBits
    For i = 0 To dataLen - 1
        AppendBits data(i), 8
    Next i
    t = capBits - mBitLen: If t > 4 Then t = 4
    AppendBits 0, t
    Do While (mBitLen Mod 8) <> 0
        AppendBits 0, 1
    Loop
    padByte = &HEC
    Do While mBitLen < capBits
        AppendBits padByte, 8
        If padByte = &HEC Then padByte = &H11 Else padByte = &HEC
    Loop

    ' Reed-Solomon per block
    blocks = n1 + n2
    ReDim blkStart(0 To blocks - 1)
    ReDim blkLen(0 To blocks - 1)
    ReDim ecAll(0 To blocks - 1, 0 To ecPer - 1)
    pos = 0
    For b = 0 To blocks - 1
        blkStart(b) = pos
        If b < n1 Then blkLen(b) = d1 Else blkLen(b) = d2
        pos = pos + blkLen(b)
    Next b
    gen = RsGenerator(ecPer)
    For b = 0 To blocks - 1
        ReDim rm(0 To ecPer - 1)
        For k = 0 To blkLen(b) - 1
            f = mBuf(blkStart(b) + k) Xor rm(0)
            For i = 0 To ecPer - 2
                rm(i) = rm(i + 1)
            Next i
            rm(ecPer - 1) = 0
            If f <> 0 Then
                For i = 0 To ecPer - 1
                    rm(i) = rm(i) Xor GfMul(gen(i + 1), f)
                Next i
            End If
        Next k
        For i = 0 To ecPer - 1
            ecAll(b, i) = rm(i)
        Next i
    Next b

    ' Interleave
    finalLen = totalData + blocks * ecPer
    ReDim res(0 To finalLen - 1)
    If n2 > 0 Then maxD = d2 Else maxD = d1
    pos = 0
    For i = 0 To maxD - 1
        For b = 0 To blocks - 1
            If i < blkLen(b) Then
                res(pos) = mBuf(blkStart(b) + i)
                pos = pos + 1
            End If
        Next b
    Next i
    For i = 0 To ecPer - 1
        For b = 0 To blocks - 1
            res(pos) = ecAll(b, i)
            pos = pos + 1
        Next b
    Next i

    ' Build matrix
    mSize = 17 + 4 * ver
    ReDim mMod(0 To mSize - 1, 0 To mSize - 1)
    ReDim mFunc(0 To mSize - 1, 0 To mSize - 1)
    DrawFunctionPatterns ver, lvl
    PlaceData res, finalLen

    bestPen = &H7FFFFFFF
    For m = 0 To 7
        ApplyMask m
        DrawFormat lvl, m
        pen = Penalty()
        If pen < bestPen Then
            bestPen = pen
            best = m
        End If
        ApplyMask m                  ' undo
    Next m
    ApplyMask best
    DrawFormat lvl, best

    CreateQRCode = WriteBmp(FilePath, ModuleSize, bitDepth, QuietZone, foreColor, backColor)
End Function

' ---------------- Bit buffer ----------------
Private Sub AppendBits(ByVal Value As Long, ByVal nBits As Long)
    Dim i As Long
    For i = nBits - 1 To 0 Step -1
        If ((Value \ CLng(2 ^ i)) And 1) = 1 Then
            mBuf(mBitLen \ 8) = mBuf(mBitLen \ 8) Or CByte(2 ^ (7 - (mBitLen Mod 8)))
        End If
        mBitLen = mBitLen + 1
    Next i
End Sub

' ---------------- UTF-8 ----------------
Private Function ToUtf8(ByVal s As String) As Byte()
    Dim b() As Byte, n As Long, i As Long, c As Long, c2 As Long
    ReDim b(0 To Len(s) * 4 + 3)
    i = 1
    Do While i <= Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 0 Then c = c + 65536
        If c >= &HD800& And c <= &HDBFF& And i < Len(s) Then
            c2 = AscW(Mid$(s, i + 1, 1))
            If c2 < 0 Then c2 = c2 + 65536
            If c2 >= &HDC00& And c2 <= &HDFFF& Then
                c = &H10000 + (c - &HD800&) * &H400& + (c2 - &HDC00&)
                i = i + 1
            End If
        End If
        If c < &H80 Then
            b(n) = c: n = n + 1
        ElseIf c < &H800 Then
            b(n) = &HC0 Or (c \ 64)
            b(n + 1) = &H80 Or (c And &H3F)
            n = n + 2
        ElseIf c < &H10000 Then
            b(n) = &HE0 Or (c \ 4096)
            b(n + 1) = &H80 Or ((c \ 64) And &H3F)
            b(n + 2) = &H80 Or (c And &H3F)
            n = n + 3
        Else
            b(n) = &HF0 Or (c \ 262144)
            b(n + 1) = &H80 Or ((c \ 4096) And &H3F)
            b(n + 2) = &H80 Or ((c \ 64) And &H3F)
            b(n + 3) = &H80 Or (c And &H3F)
            n = n + 4
        End If
        i = i + 1
    Loop
    ReDim Preserve b(0 To n - 1)
    ToUtf8 = b
End Function

' ---------------- Galois field / Reed-Solomon ----------------
Private Sub GfInit()
    Dim i As Long, x As Long
    If mGfReady Then Exit Sub
    x = 1
    For i = 0 To 254
        mExp(i) = x
        mLog(x) = i
        x = x * 2
        If x >= 256 Then x = x Xor &H11D
    Next i
    For i = 255 To 511
        mExp(i) = mExp(i - 255)
    Next i
    mGfReady = True
End Sub

Private Function GfMul(ByVal a As Long, ByVal b As Long) As Long
    If a = 0 Or b = 0 Then
        GfMul = 0
    Else
        GfMul = mExp(mLog(a) + mLog(b))
    End If
End Function

Private Function RsGenerator(ByVal degree As Long) As Long()
    Dim g() As Long, i As Long, j As Long
    ReDim g(0 To degree)
    g(0) = 1
    For i = 0 To degree - 1
        For j = i + 1 To 1 Step -1
            g(j) = g(j) Xor GfMul(g(j - 1), mExp(i))
        Next j
    Next i
    RsGenerator = g
End Function

' ---------------- Block tables (levels L, M, Q, H) ----------------
' Each entry: EC codewords per block, #blocks grp1, data/block grp1, #blocks grp2, data/block grp2
Private Sub GetBlockInfo(ByVal ver As Long, ByVal lvl As Long, ByRef ecPer As Long, _
        ByRef n1 As Long, ByRef d1 As Long, ByRef n2 As Long, ByRef d2 As Long)
    Dim t As Variant, p As Variant
    Select Case ver
        Case 1: t = Array("7,1,19,0,0", "10,1,16,0,0", "13,1,13,0,0", "17,1,9,0,0")
        Case 2: t = Array("10,1,34,0,0", "16,1,28,0,0", "22,1,22,0,0", "28,1,16,0,0")
        Case 3: t = Array("15,1,55,0,0", "26,1,44,0,0", "18,2,17,0,0", "22,2,13,0,0")
        Case 4: t = Array("20,1,80,0,0", "18,2,32,0,0", "26,2,24,0,0", "16,4,9,0,0")
        Case 5: t = Array("26,1,108,0,0", "24,2,43,0,0", "18,2,15,2,16", "22,2,11,2,12")
        Case 6: t = Array("18,2,68,0,0", "16,4,27,0,0", "24,4,19,0,0", "28,4,15,0,0")
        Case 7: t = Array("20,2,78,0,0", "18,4,31,0,0", "18,2,14,4,15", "26,4,13,1,14")
        Case 8: t = Array("24,2,97,0,0", "22,2,38,2,39", "22,4,18,2,19", "26,4,14,2,15")
        Case 9: t = Array("30,2,116,0,0", "22,3,36,2,37", "20,4,16,4,17", "24,4,12,4,13")
        Case 10: t = Array("18,2,68,2,69", "26,4,43,1,44", "24,6,19,2,20", "28,6,15,2,16")
    End Select
    p = Split(t(lvl), ",")
    ecPer = CLng(p(0)): n1 = CLng(p(1)): d1 = CLng(p(2)): n2 = CLng(p(3)): d2 = CLng(p(4))
End Sub

Private Function AlignPos(ByVal ver As Long) As Variant
    Select Case ver
        Case 1: AlignPos = Array()
        Case 2: AlignPos = Array(6, 18)
        Case 3: AlignPos = Array(6, 22)
        Case 4: AlignPos = Array(6, 26)
        Case 5: AlignPos = Array(6, 30)
        Case 6: AlignPos = Array(6, 34)
        Case 7: AlignPos = Array(6, 22, 38)
        Case 8: AlignPos = Array(6, 24, 42)
        Case 9: AlignPos = Array(6, 26, 46)
        Case 10: AlignPos = Array(6, 28, 50)
    End Select
End Function

' ---------------- Matrix construction ----------------
Private Sub SetFn(ByVal x As Long, ByVal y As Long, ByVal dark As Boolean)
    If dark Then mMod(y, x) = 1 Else mMod(y, x) = 0
    mFunc(y, x) = True
End Sub

Private Sub DrawFinder(ByVal cx As Long, ByVal cy As Long)
    Dim dx As Long, dy As Long, xx As Long, yy As Long, dist As Long
    For dy = -4 To 4
        For dx = -4 To 4
            xx = cx + dx: yy = cy + dy
            If xx >= 0 And xx < mSize And yy >= 0 And yy < mSize Then
                If Abs(dx) > Abs(dy) Then dist = Abs(dx) Else dist = Abs(dy)
                SetFn xx, yy, (dist <> 2 And dist <> 4)
            End If
        Next dx
    Next dy
End Sub

Private Sub DrawAlign(ByVal cx As Long, ByVal cy As Long)
    Dim dx As Long, dy As Long, dist As Long
    For dy = -2 To 2
        For dx = -2 To 2
            If Abs(dx) > Abs(dy) Then dist = Abs(dx) Else dist = Abs(dy)
            SetFn cx + dx, cy + dy, (dist <> 1)
        Next dx
    Next dy
End Sub

Private Sub DrawFunctionPatterns(ByVal ver As Long, ByVal lvl As Long)
    Dim i As Long, j As Long, ap As Variant, na As Long
    Dim rm As Long, bits As Long, a As Long, b As Long, dk As Boolean

    For i = 0 To mSize - 1
        SetFn 6, i, (i Mod 2 = 0)
        SetFn i, 6, (i Mod 2 = 0)
    Next i
    DrawFinder 3, 3
    DrawFinder mSize - 4, 3
    DrawFinder 3, mSize - 4

    ap = AlignPos(ver)
    na = UBound(ap) + 1
    For i = 0 To na - 1
        For j = 0 To na - 1
            If Not ((i = 0 And j = 0) Or (i = 0 And j = na - 1) Or (i = na - 1 And j = 0)) Then
                DrawAlign CLng(ap(i)), CLng(ap(j))
            End If
        Next j
    Next i

    DrawFormat lvl, 0                ' reserve format area

    If ver >= 7 Then
        rm = ver
        For i = 0 To 11
            rm = (rm * 2) Xor ((rm \ 2048) * &H1F25)
        Next i
        bits = (ver * 4096) Or rm
        For i = 0 To 17
            a = mSize - 11 + (i Mod 3)
            b = i \ 3
            dk = (((bits \ CLng(2 ^ i)) And 1) = 1)
            SetFn a, b, dk
            SetFn b, a, dk
        Next i
    End If
End Sub

Private Sub DrawFormat(ByVal lvl As Long, ByVal mask As Long)
    Dim fb As Variant, data As Long, rm As Long, bits As Long, i As Long
    fb = Array(1, 0, 3, 2)           ' L, M, Q, H format bits
    data = CLng(fb(lvl)) * 8 + mask
    rm = data
    For i = 0 To 9
        rm = (rm * 2) Xor ((rm \ 512) * &H537)
    Next i
    bits = ((data * 1024) Or rm) Xor &H5412

    For i = 0 To 5
        SetFn 8, i, FmtBit(bits, i)
    Next i
    SetFn 8, 7, FmtBit(bits, 6)
    SetFn 8, 8, FmtBit(bits, 7)
    SetFn 7, 8, FmtBit(bits, 8)
    For i = 9 To 14
        SetFn 14 - i, 8, FmtBit(bits, i)
    Next i
    For i = 0 To 7
        SetFn mSize - 1 - i, 8, FmtBit(bits, i)
    Next i
    For i = 8 To 14
        SetFn 8, mSize - 15 + i, FmtBit(bits, i)
    Next i
    SetFn 8, mSize - 8, True         ' always-dark module
End Sub

Private Function FmtBit(ByVal bits As Long, ByVal i As Long) As Boolean
    FmtBit = (((bits \ CLng(2 ^ i)) And 1) = 1)
End Function

Private Sub PlaceData(res() As Byte, ByVal n As Long)
    Dim i As Long, rt As Long, vert As Long, j As Long, x As Long, y As Long, up As Boolean
    i = 0
    rt = mSize - 1
    Do While rt >= 1
        If rt = 6 Then rt = 5
        For vert = 0 To mSize - 1
            For j = 0 To 1
                x = rt - j
                up = (((rt + 1) And 2) = 0)
                If up Then y = mSize - 1 - vert Else y = vert
                If (Not mFunc(y, x)) And (i < n * 8) Then
                    If (res(i \ 8) And CLng(2 ^ (7 - (i Mod 8)))) <> 0 Then
                        mMod(y, x) = 1
                    Else
                        mMod(y, x) = 0
                    End If
                    i = i + 1
                End If
            Next j
        Next vert
        rt = rt - 2
    Loop
End Sub

Private Sub ApplyMask(ByVal m As Long)
    Dim x As Long, y As Long, inv As Boolean
    For y = 0 To mSize - 1
        For x = 0 To mSize - 1
            If Not mFunc(y, x) Then
                Select Case m
                    Case 0: inv = ((x + y) Mod 2 = 0)
                    Case 1: inv = (y Mod 2 = 0)
                    Case 2: inv = (x Mod 3 = 0)
                    Case 3: inv = ((x + y) Mod 3 = 0)
                    Case 4: inv = (((x \ 3) + (y \ 2)) Mod 2 = 0)
                    Case 5: inv = (((x * y) Mod 2) + ((x * y) Mod 3) = 0)
                    Case 6: inv = ((((x * y) Mod 2) + ((x * y) Mod 3)) Mod 2 = 0)
                    Case 7: inv = ((((x + y) Mod 2) + ((x * y) Mod 3)) Mod 2 = 0)
                End Select
                If inv Then mMod(y, x) = mMod(y, x) Xor 1
            End If
        Next x
    Next y
End Sub

Private Function Penalty() As Long
    Dim p As Long, x As Long, y As Long, n As Long, run As Long, prev As Long, cur As Long
    Dim c As Long, k As Long, dark As Long, total As Long
    Dim pA As Variant, pB As Variant, mA As Boolean, mB As Boolean, mA2 As Boolean, mB2 As Boolean
    n = mSize

    ' Rule 1: runs of 5+ in rows and columns
    For y = 0 To n - 1
        run = 1: prev = mMod(y, 0)
        For x = 1 To n - 1
            cur = mMod(y, x)
            If cur = prev Then
                run = run + 1
                If run = 5 Then
                    p = p + 3
                ElseIf run > 5 Then
                    p = p + 1
                End If
            Else
                run = 1: prev = cur
            End If
        Next x
    Next y
    For x = 0 To n - 1
        run = 1: prev = mMod(0, x)
        For y = 1 To n - 1
            cur = mMod(y, x)
            If cur = prev Then
                run = run + 1
                If run = 5 Then
                    p = p + 3
                ElseIf run > 5 Then
                    p = p + 1
                End If
            Else
                run = 1: prev = cur
            End If
        Next y
    Next x

    ' Rule 2: 2x2 blocks
    For y = 0 To n - 2
        For x = 0 To n - 2
            c = mMod(y, x)
            If c = mMod(y, x + 1) And c = mMod(y + 1, x) And c = mMod(y + 1, x + 1) Then p = p + 3
        Next x
    Next y

    ' Rule 3: finder-like patterns
    pA = Array(1, 0, 1, 1, 1, 0, 1, 0, 0, 0, 0)
    pB = Array(0, 0, 0, 0, 1, 0, 1, 1, 1, 0, 1)
    For y = 0 To n - 1
        For x = 0 To n - 11
            mA = True: mB = True: mA2 = True: mB2 = True
            For k = 0 To 10
                If mMod(y, x + k) <> pA(k) Then mA = False
                If mMod(y, x + k) <> pB(k) Then mB = False
                If mMod(x + k, y) <> pA(k) Then mA2 = False
                If mMod(x + k, y) <> pB(k) Then mB2 = False
            Next k
            If mA Then p = p + 40
            If mB Then p = p + 40
            If mA2 Then p = p + 40
            If mB2 Then p = p + 40
        Next x
    Next y

    ' Rule 4: dark/light balance
    For y = 0 To n - 1
        For x = 0 To n - 1
            dark = dark + mMod(y, x)
        Next x
    Next y
    total = n * n
    k = (Abs(dark * 20 - total * 10) + total - 1) \ total - 1
    If k > 0 Then p = p + k * 10

    Penalty = p
End Function

' ---------------- BMP output (1 / 8 / 24-bit, bottom-up, uncompressed) ----------------
' Palette (1/8-bit): index 0 = background, index 1 = foreground.
Private Function WriteBmp(ByVal FilePath As String, ByVal pxPerModule As Long, ByVal bitDepth As Long, _
        ByVal quiet As Long, ByVal foreColor As Long, ByVal backColor As Long) As Boolean
    Dim px As Long, rowSize As Long, imgSize As Long, nColors As Long, dataOff As Long
    Dim buf() As Byte, lineBuf() As Byte, blankBuf() As Byte, bitMask(0 To 7) As Byte
    Dim r As Long, c As Long, x As Long, xStart As Long, py As Long, ypix As Long, k As Long
    Dim ff As Integer, fileOpen As Boolean, errNum As Long, errDesc As String

    px = (mSize + 2 * quiet) * pxPerModule
    rowSize = ((px * bitDepth + 31) \ 32) * 4        ' rows padded to 4 bytes
    imgSize = rowSize * px
    If bitDepth = 24 Then nColors = 0 Else nColors = 2
    dataOff = 54 + nColors * 4
    ReDim buf(0 To dataOff + imgSize - 1)

    ' BITMAPFILEHEADER
    buf(0) = 66: buf(1) = 77                          ' "BM"
    PutLong buf, 2, dataOff + imgSize
    PutLong buf, 10, dataOff
    ' BITMAPINFOHEADER
    PutLong buf, 14, 40
    PutLong buf, 18, px
    PutLong buf, 22, px
    buf(26) = 1                                       ' planes
    buf(28) = bitDepth                                ' bits per pixel
    PutLong buf, 34, imgSize
    PutLong buf, 38, 2835                             ' 72 dpi
    PutLong buf, 42, 2835
    PutLong buf, 46, nColors                          ' colours used
    PutLong buf, 50, nColors                          ' colours important
    If nColors > 0 Then
        PutBGR buf, 54, backColor                     ' palette entry 0
        PutBGR buf, 58, foreColor                     ' palette entry 1
    End If

    ' Blank (background) pixel line
    ReDim blankBuf(0 To rowSize - 1)
    If bitDepth = 24 Then
        For x = 0 To px - 1
            PutBGR blankBuf, x * 3, backColor
        Next x
        ' Quiet-zone rows at top and bottom (1/8-bit: zero bytes are already background)
        For ypix = 0 To quiet * pxPerModule - 1
            CopyLine buf, dataOff + (px - 1 - ypix) * rowSize, blankBuf, rowSize
            CopyLine buf, dataOff + ypix * rowSize, blankBuf, rowSize
        Next ypix
    End If

    k = 128
    For c = 0 To 7
        bitMask(c) = k: k = k \ 2
    Next c

    ' One pixel line per module row, copied pxPerModule times
    For r = 0 To mSize - 1
        lineBuf = blankBuf
        For c = 0 To mSize - 1
            If mMod(r, c) = 1 Then
                xStart = (c + quiet) * pxPerModule
                For x = xStart To xStart + pxPerModule - 1
                    Select Case bitDepth
                        Case 1:  lineBuf(x \ 8) = lineBuf(x \ 8) Or bitMask(x And 7)
                        Case 8:  lineBuf(x) = 1
                        Case 24: PutBGR lineBuf, x * 3, foreColor
                    End Select
                Next x
            End If
        Next c
        For py = 0 To pxPerModule - 1
            ypix = (r + quiet) * pxPerModule + py
            CopyLine buf, dataOff + (px - 1 - ypix) * rowSize, lineBuf, rowSize
        Next py
    Next r

    On Error GoTo EH
    If Len(Dir$(FilePath)) > 0 Then Kill FilePath
    ff = FreeFile
    Open FilePath For Binary Access Write As #ff
    fileOpen = True
    Put #ff, , buf
    Close #ff
    WriteBmp = True
    Exit Function
EH:
    errNum = Err.Number: errDesc = Err.Description
    If fileOpen Then Close #ff
    Err.Raise errNum, "WriteBmp", errDesc
End Function

Private Sub CopyLine(dst() As Byte, ByVal dstPos As Long, src() As Byte, ByVal n As Long)
    Dim i As Long
    For i = 0 To n - 1
        dst(dstPos + i) = src(i)
    Next i
End Sub

' Writes an OLE/RGB() colour (&HBBGGRR) as B, G, R bytes
Private Sub PutBGR(buf() As Byte, ByVal pos As Long, ByVal clr As Long)
    clr = clr And &HFFFFFF
    buf(pos) = (clr \ &H10000) And &HFF&
    buf(pos + 1) = (clr \ &H100&) And &HFF&
    buf(pos + 2) = clr And &HFF&
End Sub

Private Sub PutLong(buf() As Byte, ByVal pos As Long, ByVal v As Long)
    buf(pos) = v And &HFF&
    buf(pos + 1) = (v \ &H100&) And &HFF&
    buf(pos + 2) = (v \ &H10000) And &HFF&
    buf(pos + 3) = (v \ &H1000000) And &HFF&
End Sub
