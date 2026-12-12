Attribute VB_Name = "modVietQR"
'===============================================================================
' modVietQR - Tao / doc chuoi VietQR (EMVCo) trong Excel VBA (Windows, 2013+)
' Port logic encode/decode cua vietqr_core (Dart) sang VBA thuan.
'
' UDF:
'   =VIETQR(bank; stk; [so_tien]; [noi_dung]; [ten]; [la_so_the])
'   =VIETQR_URL(chuoi_qr; [size])     -> link anh, dung voi =IMAGE() (Excel 365)
'   =VIETQR_GET(chuoi_qr; "54")       -> "54" so tien, "38.01.00" BIN,
'                                        "38.01.01" STK, "62.08" noi dung
'   =VIETQR_VALID(chuoi_qr)           -> TRUE/FALSE (kiem tra CRC)
'===============================================================================

Option Explicit

Private Declare PtrSafe Function NormalizeString Lib "normaliz.dll" ( _
    ByVal NormForm As Long, ByVal lpSrc As LongPtr, ByVal cwSrc As Long, _
    ByVal lpDst As LongPtr, ByVal cwDst As Long) As Long

Private mBanks As Object   ' ma ngan hang -> BIN

'================================ ENCODE =======================================

Public Function VIETQR(ByVal bank As String, ByVal stk As String, _
                       Optional ByVal soTien As Variant, _
                       Optional ByVal noiDung As String, _
                       Optional ByVal ten As String, _
                       Optional ByVal laSoThe As Boolean) As Variant
    On Error GoTo EH
    VIETQR = VietQR_Encode(bank, stk, soTien, noiDung, ten, laSoThe)
    Exit Function
EH:
    VIETQR = "#VIETQR: " & Err.Description
End Function

Public Function VietQR_Encode(ByVal bank As String, ByVal stk As String, _
                              Optional ByVal soTien As Variant, _
                              Optional ByVal noiDung As String, _
                              Optional ByVal ten As String, _
                              Optional ByVal laSoThe As Boolean) As String
    Dim bin As String, amount As String, s As String

    bin = BankBin(bank)
    If Len(bin) = 0 Then Err.Raise vbObjectError + 1, , "Khong nhan dien duoc ngan hang '" & bank & "'"

    stk = Replace(Replace(Trim$(stk), " ", ""), "-", "")
    If Len(stk) = 0 Or Len(stk) > 19 Or stk Like "*[!0-9A-Za-z]*" Then _
        Err.Raise vbObjectError + 2, , "So tai khoan khong hop le"

    amount = NormalizeAmount(soTien)

    s = TLV("00", "01") & TLV("01", IIf(Len(amount) > 0, "12", "11")) & _
        TLV("38", TLV("00", "A000000727") & _
                  TLV("01", TLV("00", bin) & TLV("01", stk)) & _
                  TLV("02", IIf(laSoThe, "QRIBFTTC", "QRIBFTTA"))) & _
        TLV("53", "704") & TLV("54", amount) & TLV("58", "VN") & _
        TLV("59", UCase$(Clean(ten))) & _
        TLV("62", TLV("08", Clean(noiDung))) & "6304"

    VietQR_Encode = s & CRC16(s)
End Function

'============================ DECODE / VALIDATE ================================

Public Function VIETQR_GET(ByVal qr As String, ByVal tagPath As String) As Variant
    Dim d As Object
    On Error GoTo EH
    If Not VIETQR_VALID(qr) Then Err.Raise vbObjectError + 10, , "Sai CRC hoac sai dinh dang"
    Set d = CreateObject("Scripting.Dictionary")
    ParseTLV Trim$(qr), "", d
    If d.Exists(tagPath) Then VIETQR_GET = d(tagPath) Else VIETQR_GET = ""
    Exit Function
EH:
    VIETQR_GET = "#VIETQR: " & Err.Description
End Function

Public Function VIETQR_VALID(ByVal qr As String) As Boolean
    qr = Trim$(qr)
    If Len(qr) < 8 Then Exit Function
    If Mid$(qr, Len(qr) - 7, 4) <> "6304" Then Exit Function
    VIETQR_VALID = (UCase$(Right$(qr, 4)) = CRC16(Left$(qr, Len(qr) - 4)))
End Function

Private Sub ParseTLV(ByVal s As String, ByVal prefix As String, ByVal d As Object)
    Dim pos As Long, ln As Long, key As String
    pos = 1
    Do While pos <= Len(s)
        If pos + 3 > Len(s) Or Not Mid$(s, pos + 2, 2) Like "##" Then _
            Err.Raise vbObjectError + 11, , "TLV hong tai vi tri " & pos
        ln = CLng(Mid$(s, pos + 2, 2))
        If pos + 3 + ln > Len(s) Then Err.Raise vbObjectError + 12, , "Do dai tag khong khop"
        key = prefix & Mid$(s, pos, 2)
        d(key) = Mid$(s, pos + 4, ln)
        If IsTemplate(key) Then ParseTLV d(key), key & ".", d
        pos = pos + 4 + ln
    Loop
End Sub

' Tag long nhau: 26-51 (merchant account), 62 (additional), xx.01 trong 26-51 (beneficiary)
Private Function IsTemplate(ByVal key As String) As Boolean
    If key Like "##" Then
        IsTemplate = (Val(key) >= 26 And Val(key) <= 51) Or key = "62"
    ElseIf key Like "##.01" Then
        IsTemplate = Val(key) >= 26 And Val(key) <= 51
    End If
End Function


'=============================== NGAN HANG =====================================

' Nhan ma ngan hang (VCB, BIDV...) hoac BIN 6 so.
Private Function BankBin(ByVal bank As String) As String
    Dim k As String
    k = UCase$(Replace(Trim$(bank), " ", ""))
    If k Like "######" Then BankBin = k: Exit Function
    If mBanks Is Nothing Then InitBanks
    If mBanks.Exists(k) Then BankBin = mBanks(k)
End Function

Private Sub InitBanks()
    Dim item As Variant, p() As String, i As Long
    Set mBanks = CreateObject("Scripting.Dictionary")
    ' "BIN:ma1,ma2,..."
    For Each item In Array( _
            "970425:ABB,ABBANK", "970416:ACB,ACB", "970409:BAB,BacABank", "970418:BIDV,BIDV", "970438:BVB,BaoVietBank", "970444:CBB,CBBank", _
            "422589:CIMB,CIMB", "796500:DBS,DBSBank", "970406:DOB,DongABank", "970431:EIB,Eximbank", "970408:GPB,GPBank", "970437:HDB,HDBank", _
            "970442:HLBVN,HongLeong", "458761:HSBC,HSBC", "970455:IBK - HN,IBKHN", "970456:IBK - HCM,IBKHCM", "970415:ICB,VietinBank", _
            "970434:IVB,IndovinaBank", "970452:KLB,KienLongBank", "970449:LPB,LienVietPostBank", "970422:MB,MBBank", "970426:MSB,MSB", _
            "970428:NAB,NamABank", "970419:NCB,NCB", "801011:NHB HN,Nonghyup", "970448:OCB,OCB", "970414:Oceanbank,Oceanbank", "970439:PBVN,PublicBank", _
            "970430:PGB,PGBank", "970412:PVCB,PVcomBank", "970429:SCB,SCB", "970410:SCVN,StandardChartered", "970440:SEAB,SeABank", _
            "970400:SGICB,SaigonBank", "970443:SHB,SHB", "970403:STB,Sacombank", "970424:SHBVN,ShinhanBank", "970407:TCB,Techcombank", _
            "970423:TPB,TPBank", "970458:UOB,UnitedOverseas", "970427:VAB,VietABank", "970405:VBA,Agribank", "970436:VCB,Vietcombank", _
            "970454:VCCB,VietCapitalBank", "970441:VIB,VIB", "970433:VIETBANK,VietBank", "970432:VPB,VPBank", "970421:VRB,VRB", "970457:WVN,Woori", _
            "970462:KBHN,KookminHN", "970463:KBHCM,KookminHCM", "970446:COOPBANK,COOPBANK", "546034:CAKE,CAKE", "546035:Ubank,Ubank", "668888:KBank,KBank", _
            "971011:VNPTMONEY,VNPTMoney", "971005:VTLMONEY,ViettelMoney")

        p = Split(Split(item, ":")(1), ",")
        For i = 0 To UBound(p)
            mBanks(p(i)) = Split(item, ":")(0)
        Next i
    Next item
End Sub

'================================ HO TRO =======================================

Private Function TLV(ByVal id As String, ByVal Value As String) As String
    If Len(Value) = 0 Then Exit Function
    If Len(Value) > 99 Then Err.Raise vbObjectError + 20, , "Tag " & id & " qua 99 ky tu"
    TLV = id & Format$(Len(Value), "00") & Value
End Function

' CRC-16/CCITT-FALSE (poly 0x1021, init 0xFFFF) theo EMVCo.
Private Function CRC16(ByVal s As String) As String
    Dim crc As Long, i As Long, j As Long
    crc = &HFFFF&
    For i = 1 To Len(s)
        crc = crc Xor ((AscW(Mid$(s, i, 1)) And &HFF&) * &H100&)
        For j = 1 To 8
            crc = crc * 2
            If crc And &H10000 Then crc = crc Xor &H1021&
            crc = crc And &HFFFF&
        Next j
    Next i
    CRC16 = Right$("000" & Hex$(crc), 4)
End Function

' So nguyen duong VND, toi da 13 chu so. Rong/0 -> QR tinh.
Private Function NormalizeAmount(ByVal v As Variant) As String
    Dim s As String
    If IsMissing(v) Then Exit Function
    If IsObject(v) Then v = v.Value          ' UDF nhan tham chieu o -> lay gia tri
    If IsEmpty(v) Then Exit Function
    If IsError(v) Then Err.Raise vbObjectError + 30, , "So tien bi loi"
    s = Replace(Replace(Replace(Trim$(CStr(v)), " ", ""), ",", ""), ".", "")
    If VarType(v) <> vbString Then           ' so thuc su; chuoi "50.000" di nhanh duoi
        If CDbl(v) < 0 Or CDbl(v) <> Int(CDbl(v)) Then _
            Err.Raise vbObjectError + 31, , "So tien phai la so nguyen duong"
        s = Format$(CDbl(v), "0")
    ElseIf Len(s) > 0 And s Like String$(Len(s), "#") Then
        s = CStr(CDec(s))
    ElseIf Len(s) > 0 Then
        Err.Raise vbObjectError + 32, , "So tien khong hop le: " & v
    End If
    If s = "0" Then s = ""
    If Len(s) > 13 Then Err.Raise vbObjectError + 33, , "So tien qua lon"
    NormalizeAmount = s
End Function

' Bo dau tieng Viet (NFD), chi giu ASCII in duoc, gop khoang trang, cat 25 ky tu.
Private Function Clean(ByVal s As String) As String
    Dim buf As String, n As Long, i As Long, ch As String, out As String
    s = Replace(Replace(Trim$(s), ChrW$(&H111), "d"), ChrW$(&H110), "D")
    If Len(s) = 0 Then Exit Function
    n = NormalizeString(2, StrPtr(s), Len(s), 0, 0)
    If n > 0 Then
        buf = String$(n, vbNullChar)
        n = NormalizeString(2, StrPtr(s), Len(s), StrPtr(buf), n)
        If n > 0 Then s = Left$(buf, n)
    End If
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If AscW(ch) >= 32 And AscW(ch) <= 126 Then
            If Not (ch = " " And Right$(out, 1) = " ") Then out = out & ch
        End If
    Next i
    Clean = RTrim$(Left$(Trim$(out), 25))
End Function

