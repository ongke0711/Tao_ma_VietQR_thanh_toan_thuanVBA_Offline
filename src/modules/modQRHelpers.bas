Attribute VB_Name = "modQRHelpers"
Option Compare Database
Option Explicit
' ==========================================================
'  Tien ich anh QR cho frmTaoQRThanhToan (Access 2010+, 32/64-bit)
'  - ChepAnhVaoClipboard : chep anh (PNG/BMP/JPG...) vao clipboard
'  - ChonNoiLuuAnh  : hop thoai Save As, chon kieu PNG / JPG / BMP (Unicode)
'  - LuuAnhTheoDinhDang : chuyen + luu anh theo duoi file dich (GDI+)
'  - BoDau, UrlEncodeUtf8, U
' ==========================================================

' ---- GDI+ ----
Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type
Private Type GdiplusStartupInput
    GdiplusVersion As Long
    DebugEventCallback As LongPtr
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type
Private Declare PtrSafe Function GdiplusStartup Lib "gdiplus" (token As LongPtr, inputbuf As GdiplusStartupInput, Optional ByVal outputbuf As LongPtr = 0) As Long
Private Declare PtrSafe Sub GdiplusShutdown Lib "gdiplus" (ByVal token As LongPtr)
Private Declare PtrSafe Function GdipCreateBitmapFromFile Lib "gdiplus" (ByVal filename As LongPtr, bitmap As LongPtr) As Long
Private Declare PtrSafe Function GdipCreateHBITMAPFromBitmap Lib "gdiplus" (ByVal bitmap As LongPtr, hbmReturn As LongPtr, ByVal background As Long) As Long   ' dung cho ChepAnhVaoClipboard
Private Declare PtrSafe Function GdipSaveImageToFile Lib "gdiplus" (ByVal image As LongPtr, ByVal filename As LongPtr, clsidEncoder As GUID, ByVal encoderParams As LongPtr) As Long
Private Declare PtrSafe Function GdipDisposeImage Lib "gdiplus" (ByVal image As LongPtr) As Long
Private Declare PtrSafe Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, pclsid As GUID) As Long
Private Const CLSID_PNG As String = "{557CF406-1A04-11D3-9A73-0000F81EF32E}"

' ---- Clipboard ----
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal hObject As LongPtr) As Long
Private Const CF_BITMAP As Long = 2

' ---- Save As ----
Private Type OPENFILENAME
    lStructSize As Long
    hwndOwner As LongPtr
    hInstance As LongPtr
    lpstrFilter As LongPtr
    lpstrCustomFilter As LongPtr
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As LongPtr
    nMaxFile As Long
    lpstrFileTitle As LongPtr
    nMaxFileTitle As Long
    lpstrInitialDir As LongPtr
    lpstrTitle As LongPtr
    Flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As LongPtr
    lCustData As LongPtr
    lpfnHook As LongPtr
    lpTemplateName As LongPtr
    pvReserved As LongPtr
    dwReserved As Long
    FlagsEx As Long
End Type

Private Declare PtrSafe Function GetSaveFileNameW Lib "comdlg32" (ofn As OPENFILENAME) As Long
Private Const OFN_OVERWRITEPROMPT As Long = &H2
Private Const OFN_NOCHANGEDIR As Long = &H8
Private Const OFN_PATHMUSTEXIST As Long = &H800

' Kieu anh trong o "Save as type" (thu tu = nFilterIndex)
Public Const LOAI_PNG As Long = 1
Public Const LOAI_JPG As Long = 2
Public Const LOAI_BMP As Long = 3
Private m_LoaiLanTruoc As Long          ' nho kieu nguoi dung chon lan truoc

' ---- Bo dau ----
Private Declare PtrSafe Function NormalizeString Lib "Normaliz" (ByVal NormForm As Long, ByVal lpSrcString As LongPtr, ByVal cwSrcLength As Long, ByVal lpDstString As LongPtr, ByVal cwDstLength As Long) As Long
Private Const NormalizationD As Long = 2

Public Const CLR_NAVY As Long = 9195039      ' RGB(31, 78, 140)  #1F4E8C
Public Const CLR_NAVY_HOVER As Long = 6896150 ' RGB(22, 58, 105) #163A69
Public Const CLR_BG As Long = 16118254       ' RGB(238, 241, 245) #EEF1F5
Public Const CLR_CARD As Long = 16777215     ' trang
Public Const CLR_BORDER As Long = 14471625   ' RGB(201, 209, 220) #C9D1DC
Public Const CLR_TEXT As Long = 3154971      ' RGB(27, 36, 48)  #1B2430
Public Const CLR_MUTED As Long = 7693915     ' RGB(91, 102, 117) #5B6675
Public Const CLR_CHIP As Long = 16315633     ' RGB(241, 244, 248) #F1F4F8
Public Const CLR_ERROR As Long = 3355596     ' RGB(204, 51, 51)
Public Const CLR_OK As Long = 4553502        ' RGB(30, 123, 69)

Public Const MAX_NOIDUNG As Integer = 35    ' So ky tu toi da cua Noi dung chuyen khoan

' ==========================================================
'  Chep anh (PNG/BMP/JPG/GIF/TIFF) vao clipboard dang bitmap
' ==========================================================
Public Function ChepAnhVaoClipboard(ByVal sImagePath As String) As Boolean
    Dim si As GdiplusStartupInput, token As LongPtr
    Dim img As LongPtr, hbm As LongPtr

    si.GdiplusVersion = 1
    If GdiplusStartup(token, si) <> 0 Then Exit Function

    If GdipCreateBitmapFromFile(StrPtr(sImagePath), img) = 0 Then
        If GdipCreateHBITMAPFromBitmap(img, hbm, &HFFFFFFFF) = 0 Then   ' nen trang
            If OpenClipboard(Application.hWndAccessApp) <> 0 Then
                EmptyClipboard
                If SetClipboardData(CF_BITMAP, hbm) <> 0 Then
                    ChepAnhVaoClipboard = True      ' clipboard giu hbm, khong xoa
                Else
                    DeleteObject hbm
                End If
                CloseClipboard
            Else
                DeleteObject hbm
            End If
        End If
        GdipDisposeImage img
    End If
    GdiplusShutdown token
End Function

' ==========================================================
'  Hop thoai Save As co o "Save as type": PNG / JPG / BMP
'  - sTenGoc: ten goi y KHONG can duoi (VD "QR_1023456789")
'  - Tra ve duong dan day du DA CO duoi dung kieu, hoac "" neu bam Huy
'  - Neu nguoi dung tu go duoi .png/.jpg/.jpeg/.bmp thi ton trong duoi do
' ==========================================================
Public Function ChonNoiLuuAnh(ByVal sTenGoc As String, _
                              Optional ByVal lLoaiMacDinh As Long = 0) As String
    Dim ofn As OPENFILENAME, sFile As String, sFilter As String
    Dim sTitle As String, sPath As String, sExt As String, p As Long

    If lLoaiMacDinh = 0 Then lLoaiMacDinh = IIf(m_LoaiLanTruoc > 0, m_LoaiLanTruoc, LOAI_PNG)

    sFile = sTenGoc & String$(520 - Len(sTenGoc), vbNullChar)
    sFilter = "PNG (*.png)" & vbNullChar & "*.png" & vbNullChar & _
              "JPEG (*.jpg)" & vbNullChar & "*.jpg;*.jpeg" & vbNullChar & _
              "Bitmap (*.bmp)" & vbNullChar & "*.bmp" & vbNullChar & vbNullChar
    sTitle = "L" & ChrW$(432) & "u " & ChrW$(7843) & "nh QR" & vbNullChar     ' Luu anh QR

    With ofn
        .lStructSize = LenB(ofn)
        .hwndOwner = Application.hWndAccessApp
        .lpstrFilter = StrPtr(sFilter)
        .nFilterIndex = lLoaiMacDinh
        .lpstrFile = StrPtr(sFile)
        .nMaxFile = Len(sFile)
        .lpstrTitle = StrPtr(sTitle)
        .Flags = OFN_PATHMUSTEXIST Or OFN_NOCHANGEDIR      ' tu hoi ghi de ben duoi
    End With
    If GetSaveFileNameW(ofn) = 0 Then Exit Function

    p = InStr(sFile, vbNullChar)
    sPath = IIf(p > 0, Left$(sFile, p - 1), sFile)
    m_LoaiLanTruoc = ofn.nFilterIndex

    ' Gan duoi theo kieu da chon (neu nguoi dung khong tu go duoi hop le)
    sExt = LCase$(Mid$(sPath, InStrRev(sPath, ".") + 1))
    If InStrRev(sPath, ".") <= InStrRev(sPath, "\") Then sExt = ""
    Select Case sExt
        Case "png", "jpg", "jpeg", "bmp"
        Case Else
            Select Case ofn.nFilterIndex
                Case LOAI_JPG: sPath = sPath & ".jpg"
                Case LOAI_BMP: sPath = sPath & ".bmp"
                Case Else:     sPath = sPath & ".png"
            End Select
    End Select

    ' Hoi ghi de (lam o day vi duoi co the vua duoc them)
    If CreateObject("Scripting.FileSystemObject").FileExists(sPath) Then
        If MsgBox(UniConvert("File &#273;&#227; t&#7891;n t&#7841;i:") & vbCrLf & sPath & vbCrLf & vbCrLf & UniConvert("Ghi &#273;&#232;?"), _
                  vbQuestion + vbYesNo + vbDefaultButton2) = vbNo Then Exit Function
    End If
    ChonNoiLuuAnh = sPath
End Function

' ==========================================================
'  Hop thoai Save As (ho tro duong dan tieng Viet)
'  Tra ve duong dan day du, hoac "" neu nguoi dung bam Huy
' ==========================================================
Public Function ChonNoiLuuPNG(ByVal sTenMacDinh As String) As String
    Dim ofn As OPENFILENAME, sFile As String, sFilter As String
    Dim sExt As String, sTitle As String, p As Long

    sFile = sTenMacDinh & String$(520 - Len(sTenMacDinh), vbNullChar)
    sFilter = "PNG (*.png)" & vbNullChar & "*.png" & vbNullChar & vbNullChar
    sExt = "png" & vbNullChar
    sTitle = UniConvert("Luwu arnh QR") & vbNullChar   ' Luu anh QR

    With ofn
        .lStructSize = LenB(ofn)
        .hwndOwner = Application.hWndAccessApp
        .lpstrFilter = StrPtr(sFilter)
        .nFilterIndex = 1
        .lpstrFile = StrPtr(sFile)
        .nMaxFile = Len(sFile)
        .lpstrDefExt = StrPtr(sExt)
        .lpstrTitle = StrPtr(sTitle)
        .Flags = OFN_OVERWRITEPROMPT Or OFN_PATHMUSTEXIST Or OFN_NOCHANGEDIR
    End With

    If GetSaveFileNameW(ofn) <> 0 Then
        p = InStr(sFile, vbNullChar)
        If p > 0 Then ChonNoiLuuPNG = Left$(sFile, p - 1) Else ChonNoiLuuPNG = sFile
    End If
End Function

' ==========================================================
'  Luu anh BMP (1/8/24-bit) sang PNG - lossless, giu nguyen do sau mau
'  sNguon: duong dan file .bmp | sDich: duong dan file .png
'  Ho tro duong dan tieng Viet. Tra ve True neu luu thanh cong.
' ==========================================================
Public Function LuuAnhBMP2PNG(ByVal sNguon As String, ByVal sDich As String) As Boolean
    Dim si As GdiplusStartupInput, token As LongPtr
    Dim img As LongPtr, clsidPng As GUID

    CLSIDFromString StrPtr(CLSID_PNG), clsidPng
    si.GdiplusVersion = 1
    If GdiplusStartup(token, si) <> 0 Then Exit Function

    If GdipCreateBitmapFromFile(StrPtr(sNguon), img) = 0 Then
        LuuAnhBMP2PNG = (GdipSaveImageToFile(img, StrPtr(sDich), clsidPng, 0) = 0)
        GdipDisposeImage img
    End If
    GdiplusShutdown token
End Function

' ==========================================================
'  "Thanh toan Hoa don" -> "Thanh toan Hoa don"
' ==========================================================
Public Function BoDau(ByVal s As String) As String
    Dim n As Long, buf As String, i As Long, ch As Long, r As String
    If Len(s) = 0 Then Exit Function

    s = Replace(Replace(s, ChrW(273), "d"), ChrW(272), "D")      ' d D
    n = NormalizeString(NormalizationD, StrPtr(s), Len(s), 0, 0)
    If n <= 0 Then BoDau = s: Exit Function
    buf = String$(n, vbNullChar)
    n = NormalizeString(NormalizationD, StrPtr(s), Len(s), StrPtr(buf), n)
    If n <= 0 Then BoDau = s: Exit Function

    For i = 1 To n
        ch = AscW(Mid$(buf, i, 1)) And &HFFFF&
        If ch < &H300 Or ch > &H36F Then r = r & Mid$(buf, i, 1)   ' bo dau ket hop
    Next i
    BoDau = r
End Function


' Tra ve so tien dang chuoi chu so (VD "1250000"), hoac "" neu de trong.
' - VietQR tu dung chuoi EMV:  If s <> "" Then payload = payload & "54" & Format(Len(s), "00") & s
' - Dung API anh img.vietqr.io: If s <> "" Then url = url & "&amount=" & s
Public Function GetSoTien(frm As Form) As String
    Dim v As Variant
    v = frm!txtSoTien.Value
    If IsNull(v) Then Exit Function
    If v <= 0 Then Exit Function
    GetSoTien = Format$(v, "0")
End Function

Public Function ChiToanSo(ByVal s As String) As Boolean
    ChiToanSo = (Len(s) > 0) And Not (s Like "*[!0-9]*")
End Function

Public Function ChoPhepSua(frm As Form, ok As Boolean)
    frm.AllowAdditions = ok
    frm.AllowEdits = ok
    frm.AllowDeletions = ok
End Function

' Tra ve so thu tu cua dong dang duoc ve trong Continuous Form
' Dong trong cuoi bang (dong them moi) -> de trong
Public Function SoTTDong(frm As Form) As Variant
    On Error GoTo KhongCo
    With frm.RecordsetClone
        .Bookmark = frm.Bookmark
        SoTTDong = .AbsolutePosition + 1
    End With
    Exit Function
KhongCo:
    SoTTDong = Null
End Function

Function CheckFileExists(FilePath As String) As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(FilePath) Then
        CheckFileExists = True
    Else
        CheckFileExists = False
    End If
End Function
