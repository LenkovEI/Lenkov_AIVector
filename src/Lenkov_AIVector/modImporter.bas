Attribute VB_Name = "modImporter"
Option Explicit
Option Private Module

Public Sub ImportGeneratedResult(ByVal svgPath As String, ByVal tgtShape As Object, ByVal convertToCMYK As Boolean, Optional ByVal refPalette As Collection = Nothing)
    Dim flt As Object
    Dim sr As Object
    Dim vectorGroup As Object
    Dim isCenterlineSvg As Boolean
    
    isCenterlineSvg = (InStr(1, LCase(svgPath), "centerline_") > 0)
    
    frmGenerator.lblStatus.Caption = t("ST_IMPORT")
    DoEvents
    
    Set flt = ActiveLayer.ImportEx(svgPath)
    flt.Finish
    
    Set sr = ActiveSelectionRange
    If sr.Count = 0 Then Exit Sub
    
    If sr.Count > 1 Then
        Set vectorGroup = sr.Group
    Else
        Set vectorGroup = sr.FirstShape
    End If
    
    If isCenterlineSvg Then
        ' Для чертёжной центральной линии: заливка "Нет", острые углы и контур CfgCenterlineWidth (0,5 мм)
        ApplyCenterlineColorAndWidth vectorGroup, convertToCMYK, refPalette
    Else
        ' Для обычного вектора: удаляем белый фон, привязываем к палитре референса и переводим в CMYK/RGB
        If CfgRemoveWhiteBg Then
            RemoveWhiteBackgroundShape vectorGroup
        End If
        
        If vectorGroup.Type = cdrGroupShape Then
            If vectorGroup.Shapes.Count = 1 Then
                Set vectorGroup = vectorGroup.UngroupEx.FirstShape
            End If
        End If
        
        If Not refPalette Is Nothing Then
            If refPalette.Count > 0 Then
                frmGenerator.lblStatus.Caption = t("ST_PALETTE")
                DoEvents
                MatchVectorToPalette vectorGroup, refPalette
            End If
        End If
        
        If convertToCMYK Then
            frmGenerator.lblStatus.Caption = t("ST_CMYK")
            DoEvents
            ConvertShapeToCMYK vectorGroup
        End If
    End If
    
    ' Масштабирование и выравнивание по центру страницы или выделения
    If Not tgtShape Is Nothing Then
        If tgtShape.SizeHeight > 0 And vectorGroup.SizeHeight > 0 Then
            Dim targetRatio As Double
            Dim shapeRatio As Double
            
            targetRatio = tgtShape.SizeWidth / tgtShape.SizeHeight
            shapeRatio = vectorGroup.SizeWidth / vectorGroup.SizeHeight
            
            If targetRatio > shapeRatio Then
                vectorGroup.SizeHeight = tgtShape.SizeHeight
                vectorGroup.SizeWidth = vectorGroup.SizeHeight * shapeRatio
            Else
                vectorGroup.SizeWidth = tgtShape.SizeWidth
                vectorGroup.SizeHeight = newShapeHeightFromWidth(vectorGroup.SizeWidth, shapeRatio)
            End If
        End If
        
        vectorGroup.CenterX = tgtShape.CenterX
        vectorGroup.CenterY = tgtShape.CenterY
    Else
        vectorGroup.AlignToPage cdrAlignHCenter, cdrAlignVCenter
    End If
    
    vectorGroup.CreateSelection
End Sub

Private Sub ApplyCenterlineColorAndWidth(ByVal shp As Object, ByVal convertToCMYK As Boolean, ByVal refPalette As Collection)
    On Error Resume Next
    If shp.Type = cdrGroupShape Then
        Dim subShp As Object
        For Each subShp In shp.Shapes
            ApplyCenterlineColorAndWidth subShp, convertToCMYK, refPalette
        Next subShp
    Else
        shp.Fill.ApplyNoFill
        
        Dim lineColor As Object
        If Not refPalette Is Nothing And refPalette.Count > 0 Then
            Set lineColor = CreateRGBColor(refPalette(1)(1), refPalette(1)(2), refPalette(1)(3))
        Else
            Set lineColor = CreateRGBColor(0, 0, 0)
        End If
        
        If convertToCMYK Then
            lineColor.convertToCMYK
        End If
        
        shp.Outline.SetProperties CfgCenterlineWidth, OutlineStyles(0), lineColor
        shp.Outline.LineJoin = cdrOutlineMiterLineJoin
    End If
    On Error GoTo 0
End Sub

Private Sub RemoveWhiteBackgroundShape(ByVal grp As Object)
    On Error Resume Next
    If grp.Type <> cdrGroupShape Then Exit Sub
    
    Dim i As Long
    For i = grp.Shapes.Count To 1 Step -1
        Dim s As Object
        Set s = grp.Shapes(i)
        If s.Fill.Type = cdrUniformFill Then
            Dim c As Object
            Set c = s.Fill.UniformColor
            c.ConvertToRGB
            If c.RGBRed > 245 And c.RGBGreen > 245 And c.RGBBlue > 245 Then
                If s.SizeWidth >= grp.SizeWidth * 0.95 And s.SizeHeight >= grp.SizeHeight * 0.95 Then
                    s.Delete
                End If
            End If
        End If
    Next i
    On Error GoTo 0
End Sub

Private Sub ConvertShapeToCMYK(ByVal shp As Object)
    On Error Resume Next
    If shp.Type = cdrGroupShape Then
        Dim subShp As Object
        For Each subShp In shp.Shapes
            ConvertShapeToCMYK subShp
        Next subShp
    Else
        If shp.Fill.Type = cdrUniformFill Then
            shp.Fill.UniformColor.convertToCMYK
        End If
        
        If shp.Outline.Type <> cdrNoOutline Then
            shp.Outline.Color.convertToCMYK
        End If
    End If
    On Error GoTo 0
End Sub

Private Function newShapeHeightFromWidth(ByVal W As Double, ByVal ratio As Double) As Double
    If ratio > 0 Then
        newShapeHeightFromWidth = W / ratio
    Else
        newShapeHeightFromWidth = W
    End If
End Function
