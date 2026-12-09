Attribute VB_Name = "modStyleExtractor"
Option Explicit
Option Private Module

Public Function ExtractStyleFromSelection(ByVal selRange As Object, ByRef outColors As Collection) As String
    Set outColors = New Collection
    If selRange Is Nothing Then Exit Function
    If selRange.Count = 0 Then Exit Function
    
    EnsureAllFoldersExist
    
    Dim refPath As String
    refPath = GetRefImagePath()
    ExportSelectionToPNG selRange, refPath
    
    Dim hasOutline As Boolean
    Dim hasFills As Boolean
    Dim hasBitmap As Boolean
    Dim totalArea As Double
    Dim filledArea As Double
    totalArea = selRange.SizeWidth * selRange.SizeHeight
    
    Dim shp As Object
    For Each shp In selRange
        ScanShapeStructure shp, hasOutline, hasFills, hasBitmap, filledArea
    Next shp
    
    Dim colorStats As New Collection
    AnalyzeImagePixels refPath, colorStats, outColors
    
    Dim styleDesc As String
    styleDesc = ""
    
    Dim fillRatio As Double
    If totalArea > 0 Then fillRatio = (filledArea / totalArea) * 100
    
    If hasBitmap Or fillRatio > 80 Then
        styleDesc = styleDesc & "FULL-BLEED DENSE COMPOSITION: artwork fills 95-100% of the entire frame edge-to-edge with rich layered details and no empty white margins. "
    ElseIf fillRatio < 35 Then
        styleDesc = styleDesc & "MINIMALIST ISOLATED COMPOSITION: compact subject centered with 70% clean negative white space around it. "
    Else
        styleDesc = styleDesc & "BALANCED COMPOSITION: subject fills about 60% of the frame. "
    End If
    
    If colorStats.Count > 0 Then
        Dim colorPrompt As String
        colorPrompt = "STRICT COLOR PALETTE BY AREA COVERAGE: "
        Dim item As Variant
        For Each item In colorStats
            colorPrompt = colorPrompt & item(5) & "% " & item(6) & " (" & item(0) & "), "
        Next item
        styleDesc = styleDesc & Left(colorPrompt, Len(colorPrompt) - 2) & ". "
    End If
    
    If hasOutline And Not hasFills Then
        styleDesc = styleDesc & "STYLE: pure vector line art, crisp dark ink outlines only, zero color fills. "
    ElseIf hasOutline And hasFills Then
        styleDesc = styleDesc & "STYLE: bold graphic illustration with distinct dark contours and flat solid color fills. "
    Else
        styleDesc = styleDesc & "STYLE: lineless flat vector art, sharp geometric color blocking without outlines. "
    End If
    
    Dim ratio As Double
    If selRange.SizeHeight > 0 Then
        ratio = selRange.SizeWidth / selRange.SizeHeight
        If ratio > 1.3 Then
            styleDesc = styleDesc & "ASPECT: wide horizontal panoramic layout. "
        ElseIf ratio < 0.75 Then
            styleDesc = styleDesc & "ASPECT: tall vertical poster layout. "
        End If
    End If
    
    ExtractStyleFromSelection = styleDesc
End Function

Private Sub ExportSelectionToPNG(ByVal selRange As Object, ByVal outPath As String)
    On Error GoTo ErrExp
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(outPath) Then fso.DeleteFile outPath, True
    
    Dim opt As Object
    Set opt = CreateStructExportOptions
    opt.AntiAliasingType = cdrNormalAntiAliasing
    opt.ImageType = cdrRGBColorImage
    opt.Overwrite = True
    opt.ResolutionX = 72
    opt.ResolutionY = 72
    opt.SizeX = 256
    opt.SizeY = 256
    opt.Transparent = False
    
    Dim expFlt As Object
    Set expFlt = ActiveDocument.ExportEx(outPath, cdrPNG, cdrSelection, opt)
    expFlt.Finish
    Exit Sub
ErrExp:
    LogAction "ExportRef Warning", "Не удалось сохранить референс PNG: " & Err.Description
End Sub

Private Sub ScanShapeStructure(ByVal shp As Object, ByRef hasOutline As Boolean, ByRef hasFills As Boolean, _
                               ByRef hasBitmap As Boolean, ByRef filledArea As Double)
    On Error Resume Next
    If Not shp.PowerClip Is Nothing Then
        hasBitmap = True
        filledArea = filledArea + (shp.SizeWidth * shp.SizeHeight)
    End If
    
    If shp.Type = cdrGroupShape Then
        Dim subShp As Object
        For Each subShp In shp.Shapes
            ScanShapeStructure subShp, hasOutline, hasFills, hasBitmap, filledArea
        Next subShp
    ElseIf shp.Type = cdrBitmapShape Then
        hasBitmap = True
        filledArea = filledArea + (shp.SizeWidth * shp.SizeHeight)
    Else
        Dim shpArea As Double
        shpArea = shp.SizeWidth * shp.SizeHeight
        If shp.Fill.Type <> cdrNoFill Then
            hasFills = True
            filledArea = filledArea + shpArea
        End If
        If shp.Outline.Type <> cdrNoOutline Then
            hasOutline = True
        End If
    End If
    On Error GoTo 0
End Sub

Private Sub AnalyzeImagePixels(ByVal imgPath As String, ByRef outStats As Collection, ByRef outPalette As Collection)
    On Error GoTo ErrHandler
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(imgPath) Then Exit Sub
    
    Dim wiaImg As Object
    Set wiaImg = CreateObject("WIA.ImageFile")
    wiaImg.LoadFile imgPath
    
    Dim W As Long, H As Long
    W = wiaImg.Width
    H = wiaImg.Height
    
    Dim vec As Object
    Set vec = wiaImg.ARGBData
    
    Dim buckets As New Collection
    Dim totalSamples As Long
    Dim stepSize As Long
    stepSize = 4
    
    Dim x As Long, y As Long, idx As Long
    Dim argb As Long, r As Long, g As Long, b As Long
    
    For y = 1 To H Step stepSize
        For x = 1 To W Step stepSize
            idx = (y - 1) * W + x
            argb = vec(idx)
            
            r = (argb And &HFF0000) \ &H10000
            If r < 0 Then r = r + 256
            g = (argb And &HFF00&) \ &H100&
            b = (argb And &HFF&)
            
            totalSamples = totalSamples + 1
            
            Dim qr As Long, qg As Long, qb As Long
            qr = (r \ 42) * 42
            qg = (g \ 42) * 42
            qb = (b \ 42) * 42
            Dim key As String
            key = CStr(qr) & "_" & CStr(qg) & "_" & CStr(qb)
            
            AddPixelToBucket buckets, key, r, g, b
        Next x
    Next y
    
    If totalSamples = 0 Or buckets.Count = 0 Then Exit Sub
    
    Dim temp As New Collection
    Dim bItem As Variant
    For Each bItem In buckets
        temp.Add bItem
    Next bItem
    
    Do While temp.Count > 0 And outStats.Count < 6
        Dim maxIdx As Long, maxCnt As Long
        maxIdx = 1
        maxCnt = -1
        Dim i As Long
        For i = 1 To temp.Count
            If temp(i)(4) > maxCnt Then
                maxCnt = temp(i)(4)
                maxIdx = i
            End If
        Next i
        
        Dim best As Variant
        best = temp(maxIdx)
        temp.Remove maxIdx
        
        Dim avgR As Long, avgG As Long, avgB As Long
        avgR = best(1) \ best(4)
        avgG = best(2) \ best(4)
        avgB = best(3) \ best(4)
        
        Dim pct As Long
        pct = Round((best(4) / totalSamples) * 100)
        If pct >= 3 Then
            Dim hexCode As String
            hexCode = "#" & Right("0" & Hex(avgR), 2) & Right("0" & Hex(avgG), 2) & Right("0" & Hex(avgB), 2)
            Dim cName As String
            cName = GetEnglishColorName(avgR, avgG, avgB)
            
            outStats.Add Array(hexCode, avgR, avgG, avgB, best(4), pct, cName)
            outPalette.Add Array(hexCode, avgR, avgG, avgB)
        End If
    Loop
    Exit Sub

ErrHandler:
    LogAction "PixelScan Warning", "WIA недоступен: " & Err.Description
End Sub

Private Function GetEnglishColorName(ByVal r As Long, ByVal g As Long, ByVal b As Long) As String
    Dim brightness As Double
    brightness = (r + g + b) / 3#
    
    If brightness > 235 And Abs(r - g) < 15 And Abs(g - b) < 15 Then
        GetEnglishColorName = "pure white"
    ElseIf brightness < 35 And Abs(r - g) < 15 And Abs(g - b) < 15 Then
        GetEnglishColorName = "deep black"
    ElseIf Abs(r - g) < 18 And Abs(g - b) < 18 Then
        If brightness > 150 Then GetEnglishColorName = "light neutral gray" Else GetEnglishColorName = "charcoal dark gray"
    ElseIf r > g + 40 And r > b + 40 Then
        If g > 140 Then GetEnglishColorName = "bright orange" Else If brightness < 110 Then GetEnglishColorName = "deep crimson red" Else GetEnglishColorName = "vibrant red"
    ElseIf r > 180 And g > 160 And b < 90 Then
        GetEnglishColorName = "golden yellow"
    ElseIf g > r + 25 And g > b + 20 Then
        If b > 120 Then GetEnglishColorName = "turquoise teal" Else If brightness < 100 Then GetEnglishColorName = "dark forest green" Else GetEnglishColorName = "emerald green"
    ElseIf b > r + 30 And b > g + 20 Then
        If g > 140 Then GetEnglishColorName = "sky cyan blue" Else If brightness < 100 Then GetEnglishColorName = "deep navy blue" Else GetEnglishColorName = "royal blue"
    ElseIf r > 140 And b > 140 And g < 100 Then
        GetEnglishColorName = "rich purple violet"
    Else
        GetEnglishColorName = "warm earthy tone"
    End If
End Function

Private Sub AddPixelToBucket(ByRef buckets As Collection, ByVal key As String, ByVal r As Long, ByVal g As Long, ByVal b As Long)
    Dim i As Long
    For i = 1 To buckets.Count
        If buckets(i)(0) = key Then
            Dim upd As Variant
            upd = Array(key, buckets(i)(1) + r, buckets(i)(2) + g, buckets(i)(3) + b, buckets(i)(4) + 1)
            buckets.Remove i
            buckets.Add upd
            Exit Sub
        End If
    Next i
    buckets.Add Array(key, r, g, b, 1)
End Sub

Public Sub MatchVectorToPalette(ByVal shp As Object, ByVal paletteCol As Collection)
    If paletteCol Is Nothing Then Exit Sub
    If paletteCol.Count = 0 Then Exit Sub
    
    On Error Resume Next
    If shp.Type = cdrGroupShape Then
        Dim subShp As Object
        For Each subShp In shp.Shapes
            MatchVectorToPalette subShp, paletteCol
        Next subShp
    Else
        If shp.Fill.Type = cdrUniformFill Then
Dim c As Object
Set c = shp.Fill.UniformColor
c.ConvertToRGB
Dim bestColor As Variant
bestColor = FindClosestColor(c.RGBRed, c.RGBGreen, c.RGBBlue, paletteCol)
c.RGBAssign bestColor(1), bestColor(2), bestColor(3)
End If
End If
On Error GoTo 0
End Sub
Private Function FindClosestColor(ByVal r As Long, ByVal g As Long, ByVal b As Long, ByVal paletteCol As Collection) As Variant
Dim bestDist As Double
Dim bestItem As Variant
bestDist = 999999999#
Dim item As Variant
For Each item In paletteCol
Dim d As Double
d = (r - item(1)) ^ 2 + (g - item(2)) ^ 2 + (b - item(3)) ^ 2
If d < bestDist Then
bestDist = d
bestItem = item
End If
Next item
FindClosestColor = bestItem
End Function

