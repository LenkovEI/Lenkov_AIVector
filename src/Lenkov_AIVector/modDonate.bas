Attribute VB_Name = "modDonate"
Option Explicit
Option Private Module

Private Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" _
    (ByVal hwnd As LongPtr, ByVal lpOperation As String, ByVal lpFile As String, _
     ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As LongPtr

' === WinAPI для 100% надёжного копирования Unicode-текста в буфер обмена Windows ===
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)

Private Const CF_UNICODETEXT As Long = 13
Private Const GMEM_MOVEABLE As Long = &H2

' === Переменные математического ядра QR-кода (ISO/IEC 18004) ===
Private gfExp(0 To 511) As Integer
Private gfLog(0 To 255) As Integer
Private gfReady As Boolean
Private pow2(0 To 20) As Long

Public Function GetDonateUrl() As String
    If Trim(CfgDonateUrl) <> "" Then
        GetDonateUrl = Trim(CfgDonateUrl)
        Exit Function
    End If
    
    Dim enc As Variant
    enc = Array(33, 61, 61, 57, 58, 115, 102, 102, 43, 38, 38, 58, 61, 48, 103, 61, 38, 102, 37, 44, 39, 34, 38, 63, 102, 45, 38, 39, 40, 61, 44)
    
    Dim i As Long, res As String
    For i = LBound(enc) To UBound(enc)
        res = res & Chr$(enc(i) Xor 73)
    Next i
    GetDonateUrl = res
End Function

Public Sub OpenDonateLink()
    Dim U As String
    U = GetDonateUrl()
    If U = "" Then Exit Sub
    ShellExecute 0, "open", U, vbNullString, vbNullString, 1
End Sub

Public Sub CopyDonateLink()
    Dim sText As String
    sText = GetDonateUrl()
    If sText = "" Then Exit Sub
    
    If SetClipboardTextWinAPI(sText) Then
        MsgBoxU t("DONATE_COPIED") & vbCrLf & sText, vbInformation, t("APP_TITLE")
    Else
        MsgBoxU "Clipboard error: " & sText, vbExclamation, t("APP_TITLE")
    End If
End Sub

Private Function SetClipboardTextWinAPI(ByVal sText As String) As Boolean
    Dim hMem As LongPtr
    Dim lpMem As LongPtr
    Dim byteLen As LongPtr
    
    On Error GoTo Fail
    byteLen = (Len(sText) + 1) * 2
    hMem = GlobalAlloc(GMEM_MOVEABLE, byteLen)
    If hMem = 0 Then Exit Function
    
    lpMem = GlobalLock(hMem)
    If lpMem = 0 Then Exit Function
    
    CopyMemory lpMem, StrPtr(sText), byteLen
    GlobalUnlock hMem
    
    If OpenClipboard(0) <> 0 Then
        EmptyClipboard
        If SetClipboardData(CF_UNICODETEXT, hMem) <> 0 Then
            SetClipboardTextWinAPI = True
        End If
        CloseClipboard
    End If
    Exit Function
Fail:
    On Error Resume Next
    CloseClipboard
    SetClipboardTextWinAPI = False
End Function

Public Function GetDonateQRPath() As String
    GetDonateQRPath = GetRefDir() & "\donate_qr.bmp"
End Function

' === Главная функция получения QR-кода (офлайн, мгновенно, без интернета) ===
Public Function DownloadDonateQRCode() As String
    On Error GoTo ErrHandler
    EnsureAllFoldersExist
    
    Dim bmpPath As String
    bmpPath = GetDonateQRPath()
    
    Dim U As String
    U = GetDonateUrl()
    
    If Not CfgDonateQrEnabled Or U = "" Then
        DownloadDonateQRCode = ""
        Exit Function
    End If
    
    If GenerateDonateQRBitmap(U, bmpPath) Then
        DownloadDonateQRCode = bmpPath
    Else
        DownloadDonateQRCode = ""
    End If
    Exit Function

ErrHandler:
    LogAction "QR Error", Err.Description
    DownloadDonateQRCode = ""
End Function

' ============================================================
' ГЕНЕРАЦИЯ ОФЛАЙН BMP-ФАЙЛА QR-КОДА ДЛЯ БЛОКА ДОНАТОВ В ФОРМЕ
' ============================================================
Public Function GenerateDonateQRBitmap(ByVal donateUrl As String, ByVal bmpPath As String) As Boolean
    Dim matrix() As Integer
    Dim matSize As Integer
    
    On Error GoTo Fail
    If Not BuildQRMatrix(donateUrl, "M", matrix, matSize) Then GoTo Fail
    
    Const QZ As Long = 4 ' Тихая зона 4 модуля по стандарту ISO
    Dim scalePx As Long
    scalePx = 4 ' 4 пикселя на модуль (~148x148 px)
    
    Dim totalMod As Long
    totalMod = CLng(matSize) + QZ * 2
    Dim imgSize As Long
    imgSize = totalMod * scalePx
    
    Dim rowSize As Long
    rowSize = ((imgSize * 3 + 3) \ 4) * 4
    Dim dataSize As Long
    dataSize = rowSize * imgSize
    Dim fileSize As Long
    fileSize = 54 + dataSize
    
    Dim buf() As Byte
    ReDim buf(0 To fileSize - 1)
    
    ' Заголовок BMP (14 байт)
    buf(0) = &H42: buf(1) = &H4D ' "BM"
    PutDWord buf, 2, fileSize
    PutDWord buf, 10, 54
    
    ' Заголовок DIB BITMAPINFOHEADER (40 байт)
    PutDWord buf, 14, 40
    PutDWord buf, 18, imgSize
    PutDWord buf, 22, imgSize
    buf(26) = 1: buf(27) = 0
    buf(28) = 24: buf(29) = 0
    PutDWord buf, 34, dataSize
    
    Dim py As Long, px As Long, pos As Long
    Dim mr As Long, mc As Long, qrR As Long, qrC As Long
    Dim isDark As Boolean
    Dim colVal As Byte
    
    For py = 0 To imgSize - 1
        mr = (imgSize - 1 - py) \ scalePx
        qrR = mr - QZ
        For px = 0 To imgSize - 1
            mc = px \ scalePx
            qrC = mc - QZ
            
            isDark = False
            If qrR >= 0 And qrR < matSize And qrC >= 0 And qrC < matSize Then
                If matrix(qrR, qrC) = 1 Then isDark = True
            End If
            
            colVal = IIf(isDark, 0, 255)
            pos = 54 + py * rowSize + px * 3
            buf(pos) = colVal
            buf(pos + 1) = colVal
            buf(pos + 2) = colVal
        Next px
    Next py
    
    Dim fNum As Integer
    fNum = FreeFile
    Open bmpPath For Binary Access Write As #fNum
    Put #fNum, 1, buf
    Close #fNum
    
    GenerateDonateQRBitmap = True
    Exit Function
Fail:
    GenerateDonateQRBitmap = False
End Function

Private Sub PutDWord(ByRef buf() As Byte, ByVal offset As Long, ByVal val As Long)
    buf(offset) = val And &HFF&
    buf(offset + 1) = (val \ &H100&) And &HFF&
    buf(offset + 2) = (val \ &H10000) And &HFF&
    buf(offset + 3) = (val \ &H1000000) And &HFF&
End Sub

' ============================================================
' МАТЕМАТИЧЕСКОЕ ЯДРО QR-КОДА (ISO/IEC 18004, ВЕРСИИ 1–20)
' ============================================================
Private Function BuildQRMatrix(ByVal sText As String, ByVal ecStr As String, ByRef outMatrix() As Integer, ByRef outSize As Integer) As Boolean
    Dim utf8() As Byte
    Dim byteCount As Integer
    Dim ecIdx As Integer ' 0=L, 1=M, 2=Q, 3=H
    Dim ver As Integer
    Dim totalCodewords As Integer, ecPerBlock As Integer, numBlocks1 As Integer, dataPerBlock1 As Integer, numBlocks2 As Integer, dataPerBlock2 As Integer
    Dim bitStream() As Integer
    Dim bitLen As Integer
    Dim dataCW() As Integer
    Dim finalCW() As Integer
    Dim mat() As Integer
    Dim isFunc() As Boolean
    Dim sz As Integer
    Dim bestMask As Integer, bestPenalty As Long, curPenalty As Long
    Dim testMat() As Integer
    Dim m As Integer
    
    InitTables
    utf8 = StringToUTF8Bytes(sText)
    byteCount = UBound(utf8) - LBound(utf8) + 1
    
    Select Case UCase$(ecStr)
        Case "L": ecIdx = 0
        Case "M": ecIdx = 1
        Case "Q": ecIdx = 2
        Case "H": ecIdx = 3
        Case Else: ecIdx = 1
    End Select
    
    ver = 0
    Dim v As Integer, capBytes As Integer
    For v = 1 To 20
        GetVersionParams v, ecIdx, totalCodewords, ecPerBlock, numBlocks1, dataPerBlock1, numBlocks2, dataPerBlock2
        capBytes = (numBlocks1 * dataPerBlock1 + numBlocks2 * dataPerBlock2) - IIf(v <= 9, 2, 3)
        If byteCount <= capBytes Then
            ver = v
            Exit For
        End If
    Next v
    
    If ver = 0 Then
        BuildQRMatrix = False
        Exit Function
    End If
    
    Dim totalDataCW As Integer
    totalDataCW = numBlocks1 * dataPerBlock1 + numBlocks2 * dataPerBlock2
    ReDim bitStream(0 To totalDataCW * 8 + 32)
    bitLen = 0
    
    AppendBits bitStream, bitLen, 4, 4 ' Mode: Byte (0100)
    AppendBits bitStream, bitLen, byteCount, IIf(ver <= 9, 8, 16)
    
    Dim i As Integer
    For i = LBound(utf8) To UBound(utf8)
        AppendBits bitStream, bitLen, CInt(utf8(i)), 8
    Next i
    
    Dim maxBits As Integer
    maxBits = totalDataCW * 8
    Dim termLen As Integer
    termLen = maxBits - bitLen
    If termLen > 4 Then termLen = 4
    If termLen > 0 Then AppendBits bitStream, bitLen, 0, termLen
    
    Do While (bitLen Mod 8) <> 0
        AppendBits bitStream, bitLen, 0, 1
    Loop
    
    ReDim dataCW(0 To totalDataCW - 1)
    Dim cwIdx As Integer, bVal As Integer, bBit As Integer
    cwIdx = 0
    For i = 0 To bitLen - 1 Step 8
        bVal = 0
        For bBit = 0 To 7
            bVal = bVal * 2 + bitStream(i + bBit)
        Next bBit
        dataCW(cwIdx) = bVal
        cwIdx = cwIdx + 1
    Next i
    
    Dim padToggle As Boolean
    padToggle = True
    Do While cwIdx < totalDataCW
        dataCW(cwIdx) = IIf(padToggle, 236, 17)
        padToggle = Not padToggle
        cwIdx = cwIdx + 1
    Loop
    
    finalCW = EncodeBlocksAndInterleave(dataCW, ecPerBlock, numBlocks1, dataPerBlock1, numBlocks2, dataPerBlock2)
    sz = ver * 4 + 17
    ReDim mat(0 To sz - 1, 0 To sz - 1)
    ReDim isFunc(0 To sz - 1, 0 To sz - 1)
    
    PlaceFunctionPatterns ver, sz, mat, isFunc
    PlaceDataBits sz, mat, isFunc, finalCW
    
    bestPenalty = 2147483647
    bestMask = 0
    For m = 0 To 7
        testMat = mat
        ApplyMask sz, testMat, isFunc, m
        PlaceFormatInfo sz, testMat, ecIdx, m
        curPenalty = CalcPenalty(sz, testMat)
        If curPenalty < bestPenalty Then
            bestPenalty = curPenalty
            bestMask = m
        End If
    Next m
    
    ApplyMask sz, mat, isFunc, bestMask
    PlaceFormatInfo sz, mat, ecIdx, bestMask
    
    outMatrix = mat
    outSize = sz
    BuildQRMatrix = True
    End Function
Private Sub InitTables()
If gfReady Then Exit Sub
Dim x As Integer, i As Integer
x = 1
For i = 0 To 254
gfExp(i) = x
gfLog(x) = i
x = x * 2
If x >= 256 Then x = x Xor 285
Next i
For i = 255 To 511
gfExp(i) = gfExp(i - 255)
Next i
Dim p As Long
p = 1
For i = 0 To 20
pow2(i) = p
p = p * 2
Next i
gfReady = True
End Sub
Private Function GFMul(ByVal a As Integer, ByVal b As Integer) As Integer
If a = 0 Or b = 0 Then
GFMul = 0
Else
GFMul = gfExp(gfLog(a) + gfLog(b))
End If
End Function
Private Function RSGeneratorPoly(ByVal degree As Integer) As Integer()
Dim poly() As Integer, nextPoly() As Integer
Dim i As Integer, j As Integer
ReDim poly(0 To 0)
poly(0) = 1
For i = 0 To degree - 1
ReDim nextPoly(0 To UBound(poly) + 1)
For j = 0 To UBound(poly)
nextPoly(j) = nextPoly(j) Xor poly(j)
nextPoly(j + 1) = nextPoly(j + 1) Xor GFMul(poly(j), gfExp(i))
Next j
poly = nextPoly
Next i
RSGeneratorPoly = poly
End Function
Private Function RSComputeECC(ByRef data() As Integer, ByVal ecLen As Integer) As Integer()
Dim gen() As Integer, remBytes() As Integer
Dim i As Integer, j As Integer, factor As Integer
gen = RSGeneratorPoly(ecLen)
ReDim remBytes(0 To ecLen - 1)
For i = LBound(data) To UBound(data)
factor = data(i) Xor remBytes(0)
For j = 0 To ecLen - 2
remBytes(j) = remBytes(j + 1)
Next j
remBytes(ecLen - 1) = 0
If factor <> 0 Then
For j = 0 To ecLen - 1
remBytes(j) = remBytes(j) Xor GFMul(gen(j + 1), factor)
Next j
End If
Next i
RSComputeECC = remBytes
End Function
Private Function EncodeBlocksAndInterleave(ByRef dataCW() As Integer, ByVal ecPerBlock As Integer, _
ByVal nB1 As Integer, ByVal dB1 As Integer, _
ByVal nB2 As Integer, ByVal dB2 As Integer) As Integer()
Dim totalBlocks As Integer
totalBlocks = nB1 + nB2
Dim blocksData() As Variant
Dim blocksECC() As Variant
ReDim blocksData(0 To totalBlocks - 1)
ReDim blocksECC(0 To totalBlocks - 1)
Dim pos As Integer, b As Integer, k As Integer, bLen As Integer
Dim tmpData() As Integer
pos = 0
For b = 0 To totalBlocks - 1
bLen = IIf(b < nB1, dB1, dB2)
ReDim tmpData(0 To bLen - 1)
For k = 0 To bLen - 1
tmpData(k) = dataCW(pos)
pos = pos + 1
Next k
blocksData(b) = tmpData
blocksECC(b) = RSComputeECC(tmpData, ecPerBlock)
Next b
Dim maxDataLen As Integer
maxDataLen = IIf(nB2 > 0, dB2, dB1)
Dim res() As Integer
ReDim res(0 To (UBound(dataCW) + 1) + totalBlocks * ecPerBlock - 1)
Dim rIdx As Integer
rIdx = 0
For k = 0 To maxDataLen - 1
For b = 0 To totalBlocks - 1
tmpData = blocksData(b)
If k <= UBound(tmpData) Then
res(rIdx) = tmpData(k)
rIdx = rIdx + 1
End If
Next b
Next k
For k = 0 To ecPerBlock - 1
For b = 0 To totalBlocks - 1
tmpData = blocksECC(b)
res(rIdx) = tmpData(k)
rIdx = rIdx + 1
Next b
Next k
EncodeBlocksAndInterleave = res
End Function
Private Sub PlaceFunctionPatterns(ByVal ver As Integer, ByVal sz As Integer, ByRef mat() As Integer, ByRef isFunc() As Boolean)
Dim c As Integer, i As Integer
PlaceFinder 0, 0, sz, mat, isFunc
PlaceFinder 0, sz - 7, sz, mat, isFunc
PlaceFinder sz - 7, 0, sz, mat, isFunc
For c = 8 To sz - 9
SetFuncModule 6, c, IIf((c Mod 2) = 0, 1, 0), mat, isFunc
SetFuncModule c, 6, IIf((c Mod 2) = 0, 1, 0), mat, isFunc
Next c
If ver >= 2 Then
Dim apCoords() As Integer
apCoords = GetAlignmentCoords(ver)
Dim j As Integer, ar As Integer, ac As Integer
For i = LBound(apCoords) To UBound(apCoords)
For j = LBound(apCoords) To UBound(apCoords)
ar = apCoords(i)
ac = apCoords(j)
If Not ((ar <= 8 And ac <= 8) Or _
(ar <= 8 And ac >= sz - 9) Or _
(ar >= sz - 9 And ac <= 8)) Then
PlaceAlignment ar, ac, mat, isFunc
End If
Next j
Next i
End If
For i = 0 To 8
If i <> 6 Then
SetFuncModule 8, i, 0, mat, isFunc
SetFuncModule i, 8, 0, mat, isFunc
End If
Next i
For i = 0 To 7
SetFuncModule 8, sz - 1 - i, 0, mat, isFunc
SetFuncModule sz - 1 - i, 8, 0, mat, isFunc
Next i
SetFuncModule sz - 8, 8, 1, mat, isFunc
If ver >= 7 Then
PlaceVersionInfo ver, sz, mat, isFunc
End If
End Sub
Private Sub PlaceFinder(ByVal row As Integer, ByVal col As Integer, ByVal sz As Integer, ByRef mat() As Integer, ByRef isFunc() As Boolean)
Dim r As Integer, c As Integer, rr As Integer, cc As Integer, v As Integer
For r = -1 To 7
For c = -1 To 7
rr = row + r
cc = col + c
If rr >= 0 And rr < sz And cc >= 0 And cc < sz Then
If r >= 0 And r <= 6 And c >= 0 And c <= 6 And _
(r = 0 Or r = 6 Or c = 0 Or c = 6 Or (r >= 2 And r <= 4 And c >= 2 And c <= 4)) Then
v = 1
Else
v = 0
End If
SetFuncModule rr, cc, v, mat, isFunc
End If
Next c
Next r
End Sub
Private Sub PlaceAlignment(ByVal row As Integer, ByVal col As Integer, ByRef mat() As Integer, ByRef isFunc() As Boolean)
Dim r As Integer, c As Integer, v As Integer
For r = -2 To 2
For c = -2 To 2
If Abs(r) = 2 Or Abs(c) = 2 Or (r = 0 And c = 0) Then v = 1 Else v = 0
SetFuncModule row + r, col + c, v, mat, isFunc
Next c
Next r
End Sub
Private Sub PlaceVersionInfo(ByVal ver As Integer, ByVal sz As Integer, ByRef mat() As Integer, ByRef isFunc() As Boolean)
Dim vBits As Long
Dim i As Integer, bit As Integer
Select Case ver
Case 7:  vBits = &H7C94&
Case 8:  vBits = &H85BC&
Case 9:  vBits = &H9A99&
Case 10: vBits = &HA4D3&
Case 11: vBits = &HBBF6&
Case 12: vBits = &HC762&
Case 13: vBits = &HD847&
Case 14: vBits = &HE60D&
Case 15: vBits = &HF928&
Case 16: vBits = &H10B78
Case 17: vBits = &H1145D
Case 18: vBits = &H12A17
Case 19: vBits = &H13532
Case 20: vBits = &H149A6
Case Else: Exit Sub
End Select
For i = 0 To 17
bit = (vBits \ pow2(i)) And 1
SetFuncModule sz - 11 + (i Mod 3), i \ 3, bit, mat, isFunc
SetFuncModule i \ 3, sz - 11 + (i Mod 3), bit, mat, isFunc
Next i
End Sub
Private Sub SetFuncModule(ByVal r As Integer, ByVal c As Integer, ByVal v As Integer, ByRef mat() As Integer, ByRef isFunc() As Boolean)
mat(r, c) = v
isFunc(r, c) = True
End Sub
Private Sub PlaceDataBits(ByVal sz As Integer, ByRef mat() As Integer, ByRef isFunc() As Boolean, ByRef cw() As Integer)
Dim rightCol As Integer, vert As Integer, r As Integer, c As Integer, j As Integer
Dim bitIdx As Long, totalBits As Long, bitVal As Integer
totalBits = CLng(UBound(cw) + 1) * 8
bitIdx = 0
vert = -1
r = sz - 1
For rightCol = sz - 1 To 1 Step -2
If rightCol = 6 Then rightCol = 5
Do While r >= 0 And r < sz
For j = 0 To 1
c = rightCol - j
If Not isFunc(r, c) Then
If bitIdx < totalBits Then
bitVal = (CLng(cw(bitIdx \ 8)) \ pow2(7 - (bitIdx Mod 8))) And 1
bitIdx = bitIdx + 1
Else
bitVal = 0
End If
mat(r, c) = bitVal
End If
Next j
r = r + vert
Loop
vert = -vert
r = r + vert
Next rightCol
End Sub
Private Sub ApplyMask(ByVal sz As Integer, ByRef mat() As Integer, ByRef isFunc() As Boolean, ByVal mask As Integer)
Dim r As Integer, c As Integer, inv As Boolean
For r = 0 To sz - 1
For c = 0 To sz - 1
If Not isFunc(r, c) Then
Select Case mask
Case 0: inv = ((r + c) Mod 2 = 0)
Case 1: inv = (r Mod 2 = 0)
Case 2: inv = (c Mod 3 = 0)
Case 3: inv = ((r + c) Mod 3 = 0)
Case 4: inv = (((r \ 2) + (c \ 3)) Mod 2 = 0)
Case 5: inv = (((r * c) Mod 2) + ((r * c) Mod 3) = 0)
Case 6: inv = (((((r * c) Mod 2) + ((r * c) Mod 3)) Mod 2) = 0)
Case 7: inv = (((((r + c) Mod 2) + ((r * c) Mod 3)) Mod 2) = 0)
End Select
If inv Then mat(r, c) = mat(r, c) Xor 1
End If
Next c
Next r
End Sub
Private Sub PlaceFormatInfo(ByVal sz As Integer, ByRef mat() As Integer, ByVal ecIdx As Integer, ByVal mask As Integer)
Dim ecBits As Integer, data As Long, remBits As Long, i As Integer, bits As Long, bit As Integer
Select Case ecIdx
Case 0: ecBits = 1
Case 1: ecBits = 0
Case 2: ecBits = 3
Case 3: ecBits = 2
End Select
data = (ecBits * 8) Or mask
remBits = data
For i = 0 To 9
remBits = (remBits * 2) Xor (((remBits \ 512) And 1) * &H537&)
Next i
bits = ((data * 1024&) Or remBits) Xor &H5412&
For i = 0 To 5
bit = (bits \ pow2(14 - i)) And 1
mat(8, i) = bit
Next i
mat(8, 7) = (bits \ pow2(8)) And 1
mat(8, 8) = (bits \ pow2(7)) And 1
mat(7, 8) = (bits \ pow2(6)) And 1
For i = 0 To 5
bit = (bits \ pow2(5 - i)) And 1
mat(5 - i, 8) = bit
Next i
For i = 0 To 6
bit = (bits \ pow2(14 - i)) And 1
mat(sz - 1 - i, 8) = bit
Next i
For i = 0 To 7
bit = (bits \ pow2(7 - i)) And 1
mat(8, sz - 8 + i) = bit
Next i
End Sub
Private Function CalcPenalty(ByVal sz As Integer, ByRef mat() As Integer) As Long
Dim pen As Long, r As Integer, c As Integer, runLen As Integer, curColor As Integer, darkCount As Long
pen = 0
For r = 0 To sz - 1
runLen = 1
curColor = mat(r, 0)
For c = 1 To sz - 1
If mat(r, c) = curColor Then
runLen = runLen + 1
If runLen = 5 Then pen = pen + 3 Else If runLen > 5 Then pen = pen + 1
Else
curColor = mat(r, c)
runLen = 1
End If
Next c
Next r
For c = 0 To sz - 1
runLen = 1
curColor = mat(0, c)
For r = 1 To sz - 1
If mat(r, c) = curColor Then
runLen = runLen + 1
If runLen = 5 Then pen = pen + 3 Else If runLen > 5 Then pen = pen + 1
Else
curColor = mat(r, c)
runLen = 1
End If
Next r
Next c
For r = 0 To sz - 2
For c = 0 To sz - 2
If mat(r, c) = mat(r, c + 1) And mat(r, c) = mat(r + 1, c) And mat(r, c) = mat(r + 1, c + 1) Then
pen = pen + 3
End If
Next c
Next r
darkCount = 0
For r = 0 To sz - 1
For c = 0 To sz - 1
If mat(r, c) = 1 Then darkCount = darkCount + 1
Next c
Next r
Dim pct As Long
pct = Abs((darkCount * 100) \ (CLng(sz) * sz) - 50) \ 5
pen = pen + pct * 10
CalcPenalty = pen
End Function
Private Sub AppendBits(ByRef arr() As Integer, ByRef pos As Integer, ByVal val As Integer, ByVal nBits As Integer)
Dim i As Integer
For i = nBits - 1 To 0 Step -1
arr(pos) = (CLng(val) \ pow2(i)) And 1
pos = pos + 1
Next i
End Sub
Private Function StringToUTF8Bytes(ByVal sText As String) As Byte()
Dim res() As Byte
Dim i As Long, c As Long, n As Long
ReDim res(0 To Len(sText) * 4 + 4)
n = 0
For i = 1 To Len(sText)
c = AscW(Mid$(sText, i, 1)) And 65535
If c < 128 Then
res(n) = CByte(c): n = n + 1
ElseIf c < 2048 Then
res(n) = CByte(192 + (c \ 64)): n = n + 1
res(n) = CByte(128 + (c Mod 64)): n = n + 1
ElseIf c >= 55296 And c <= 56319 And i < Len(sText) Then
i = i + 1
c = 65536 + (c - 55296) * 1024 + (AscW(Mid$(sText, i, 1)) And 65535) - 56320
res(n) = CByte(240 + (c \ 262144)): n = n + 1
res(n) = CByte(128 + ((c \ 4096) Mod 64)): n = n + 1
res(n) = CByte(128 + ((c \ 64) Mod 64)): n = n + 1
res(n) = CByte(128 + (c Mod 64)): n = n + 1
Else
res(n) = CByte(224 + (c \ 4096)): n = n + 1
res(n) = CByte(128 + ((c \ 64) Mod 64)): n = n + 1
res(n) = CByte(128 + (c Mod 64)): n = n + 1
End If
Next i
If n = 0 Then
ReDim res(0 To 0)
Else
ReDim Preserve res(0 To n - 1)
End If
StringToUTF8Bytes = res
End Function
Private Function GetAlignmentCoords(ByVal ver As Integer) As Integer()
Dim s As String
Select Case ver
Case 2: s = "6,18"
Case 3: s = "6,22"
Case 4: s = "6,26"
Case 5: s = "6,30"
Case 6: s = "6,34"
Case 7: s = "6,22,38"
Case 8: s = "6,24,42"
Case 9: s = "6,26,46"
Case 10: s = "6,28,50"
Case 11: s = "6,30,54"
Case 12: s = "6,32,58"
Case 13: s = "6,34,62"
Case 14: s = "6,26,46,66"
Case 15: s = "6,26,48,70"
Case 16: s = "6,26,50,74"
Case 17: s = "6,30,54,78"
Case 18: s = "6,30,56,82"
Case 19: s = "6,30,58,86"
Case 20: s = "6,34,62,90"
End Select
Dim parts() As String, res() As Integer, i As Integer
parts = Split(s, ",")
ReDim res(0 To UBound(parts))
For i = 0 To UBound(parts)
res(i) = CInt(parts(i))
Next i
GetAlignmentCoords = res
End Function
Private Sub GetVersionParams(ByVal ver As Integer, ByVal ecIdx As Integer, _
ByRef totalCW As Integer, ByRef ecPerBlock As Integer, _
ByRef nB1 As Integer, ByRef dB1 As Integer, _
ByRef nB2 As Integer, ByRef dB2 As Integer)
Dim rowStr As String
Select Case ver * 10 + ecIdx
Case 10: rowStr = "26,7,1,19,0,0":        Case 11: rowStr = "26,10,1,16,0,0":       Case 12: rowStr = "26,13,1,13,0,0":       Case 13: rowStr = "26,17,1,9,0,0"
Case 20: rowStr = "44,10,1,34,0,0":       Case 21: rowStr = "44,16,1,28,0,0":       Case 22: rowStr = "44,22,1,22,0,0":       Case 23: rowStr = "44,28,1,16,0,0"
Case 30: rowStr = "70,15,1,55,0,0":       Case 31: rowStr = "70,26,1,44,0,0":       Case 32: rowStr = "70,18,2,17,0,0":       Case 33: rowStr = "70,22,2,13,0,0"
Case 40: rowStr = "100,20,1,80,0,0":      Case 41: rowStr = "100,18,2,32,0,0":      Case 42: rowStr = "100,26,2,24,0,0":      Case 43: rowStr = "100,16,4,9,0,0"
Case 50: rowStr = "134,26,1,108,0,0":     Case 51: rowStr = "134,24,2,43,0,0":      Case 52: rowStr = "134,18,2,15,2,16":     Case 53: rowStr = "134,22,2,11,2,12"
Case 60: rowStr = "172,18,2,68,0,0":      Case 61: rowStr = "172,16,4,27,0,0":      Case 62: rowStr = "172,24,4,19,0,0":      Case 63: rowStr = "172,28,4,15,0,0"
Case 70: rowStr = "196,20,2,78,0,0":      Case 71: rowStr = "196,18,4,31,0,0":      Case 72: rowStr = "196,18,2,14,4,15":     Case 73: rowStr = "196,26,4,13,1,14"
Case 80: rowStr = "242,24,2,97,0,0":      Case 81: rowStr = "242,22,2,38,2,39":     Case 82: rowStr = "242,22,4,18,2,19":     Case 83: rowStr = "242,26,4,14,2,15"
Case 90: rowStr = "292,30,2,116,0,0":     Case 91: rowStr = "292,22,3,36,2,37":     Case 92: rowStr = "292,20,4,16,4,17":     Case 93: rowStr = "292,24,4,12,4,13"
Case 100: rowStr = "346,18,2,68,2,69":    Case 101: rowStr = "346,26,4,43,1,44":    Case 102: rowStr = "346,24,6,19,2,20":    Case 103: rowStr = "346,28,6,15,2,16"
Case 110: rowStr = "404,20,4,81,0,0":     Case 111: rowStr = "404,30,1,50,4,51":    Case 112: rowStr = "404,28,4,22,4,23":    Case 113: rowStr = "404,24,3,12,8,13"
Case 120: rowStr = "466,24,2,92,2,93":    Case 121: rowStr = "466,22,6,36,2,37":    Case 122: rowStr = "466,26,4,20,6,21":    Case 123: rowStr = "466,28,7,14,4,15"
Case 130: rowStr = "532,26,4,107,0,0":    Case 131: rowStr = "532,22,8,37,1,38":    Case 132: rowStr = "532,24,8,20,4,21":    Case 133: rowStr = "532,22,12,11,4,12"
Case 140: rowStr = "581,30,3,115,1,116":  Case 141: rowStr = "581,24,4,40,5,41":    Case 142: rowStr = "581,20,11,16,5,17":   Case 143: rowStr = "581,24,11,12,5,13"
Case 150: rowStr = "655,22,5,87,1,88":    Case 151: rowStr = "655,24,5,41,5,42":    Case 152: rowStr = "655,30,5,24,7,25":    Case 153: rowStr = "655,24,11,12,7,13"
Case 160: rowStr = "733,24,5,98,1,99":    Case 161: rowStr = "733,28,7,45,3,46":    Case 162: rowStr = "733,24,15,19,2,20":   Case 163: rowStr = "733,30,3,15,13,16"
Case 170: rowStr = "815,28,1,107,5,108":  Case 171: rowStr = "815,28,10,46,1,47":   Case 172: rowStr = "815,28,1,22,15,23":   Case 173: rowStr = "815,28,2,14,17,15"
Case 180: rowStr = "901,30,5,120,1,121":  Case 181: rowStr = "901,26,9,43,4,44":    Case 182: rowStr = "901,28,17,22,1,23":   Case 183: rowStr = "901,28,2,14,19,15"
Case 190: rowStr = "991,28,3,113,4,114":  Case 191: rowStr = "991,26,3,44,11,45":   Case 192: rowStr = "991,26,17,21,4,22":   Case 193: rowStr = "991,26,9,13,16,14"
Case 200: rowStr = "1085,28,3,107,5,108": Case 201: rowStr = "1085,26,3,41,13,42":  Case 202: rowStr = "1085,30,15,24,5,25":  Case 203: rowStr = "1085,28,15,15,10,16"
End Select
Dim p() As String
p = Split(rowStr, ",")
totalCW = CInt(p(0))
ecPerBlock = CInt(p(1))
nB1 = CInt(p(2))
dB1 = CInt(p(3))
nB2 = CInt(p(4))
dB2 = CInt(p(5))
End Sub

