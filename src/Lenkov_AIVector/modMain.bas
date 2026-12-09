Attribute VB_Name = "modMain"
Option Explicit

Public Sub ShowAIGenerator()
    LoadConfiguration
    frmGenerator.Show vbModeless
    DoEvents
    CheckForUpdates False
End Sub

Public Sub ExecuteGeneration(ByVal prompt As String, ByVal model As String, ByVal variants As Integer, _
                             ByVal useSelection As Boolean, ByVal colorPrecision As Integer, _
                             ByVal useCMYK As Boolean, ByVal loraName As String, ByVal loraStrength As Double)
                             
    If ActiveDocument Is Nothing Then
        MsgBoxU t("MSG_NO_DOC"), vbCritical, t("APP_TITLE")
        Exit Sub
    End If
    
    EnsureAllFoldersExist
    LogAction "Start", "Model: " & model & " | LoRA: " & loraName & " (" & loraStrength & ") | Colors: " & colorPrecision & " | Prompt: " & prompt
    
    On Error GoTo ErrHandler
    
    ' 1. Анализ стиля и заполняемости выделенного объекта (если включено)
    Dim targetShape As Object
    Dim styleHint As String
    Dim refPalette As Collection
    styleHint = ""
    
    If useSelection And ActiveSelectionRange.Count > 0 Then
        frmGenerator.lblStatus.Caption = t("ST_STYLE")
        DoEvents
        
        styleHint = ExtractStyleFromSelection(ActiveSelectionRange, refPalette)
        LogAction "StyleExtracted", styleHint
        
        If ActiveSelectionRange.Count > 1 Then
            Set targetShape = ActiveSelectionRange.Group
        Else
            Set targetShape = ActiveSelectionRange.FirstShape
        End If
    Else
        Set targetShape = Nothing
    End If
    
    ' 2. Перевод и оптимизация промта в Ollama
    frmGenerator.lblStatus.Caption = t("ST_OLLAMA")
    DoEvents
    Dim finalPrompt As String
    finalPrompt = TranslatePromptForFlux(prompt, styleHint, (colorPrecision = 1), (colorPrecision = -1), loraName, colorPrecision)
    LogAction "FinalPrompt", finalPrompt
    
    ' 3. Проверка и автозапуск ComfyUI
    If Not IsComfyRunning() Then
        frmGenerator.lblStatus.Caption = t("ST_COMFY_START")
        DoEvents
        StartComfyServer
        
        Dim i As Integer
        For i = 1 To 180
            DoEvents
            If IsComfyRunning() Then Exit For
            Pause 500
            frmGenerator.lblStatus.Caption = t("ST_COMFY_WAIT") & Int(i * 0.5) & t("ST_SEC")
        Next i
        
        If Not IsComfyRunning() Then
            LogAction "ComfyUI Error", "ComfyUI startup timeout (90s)."
            MsgBoxU t("ST_COMFY_TIMEOUT") & GetLogFilePath(), vbCritical, t("APP_TITLE")
            Exit Sub
        End If
    End If
    
    Dim targetDoc As Document
    Dim targetPage As Page
    Set targetDoc = ActiveDocument
    Set targetPage = ActivePage
    
    Dim successCount As Integer
    Dim offset As Double
    offset = 0
    Dim baseX As Double, baseY As Double
    
    If targetShape Is Nothing Then
        baseX = targetPage.SizeWidth / 2
        baseY = targetPage.SizeHeight / 2
    Else
        baseX = targetShape.CenterX
        baseY = targetShape.CenterY
    End If
    
    ' 4. Цикл генерации вариантов в фоне (интерфейс CorelDRAW полностью доступен)
    Dim v As Integer
    For v = 1 To variants
        Dim genError As String
        Dim outPath As String
        
        frmGenerator.lblStatus.Caption = t("ST_GEN_VAR") & v & "/" & variants & "..."
        DoEvents
        
        outPath = GenerateOutputComfy(finalPrompt, model, colorPrecision, loraName, loraStrength, genError)
        
        If outPath <> "" Then
            LogAction "Success", "Variant " & v & " ready: " & outPath
            
            Application.Optimization = True
            Application.EventsEnabled = False
            targetDoc.Unit = cdrMillimeter
            targetDoc.BeginCommandGroup "AI Vector " & v
            
            ImportGeneratedResult outPath, targetShape, useCMYK, refPalette
            
            If variants > 1 Then
                Dim lastShape As Object
                Set lastShape = ActiveShape
                If Not lastShape Is Nothing Then
                    lastShape.CenterX = baseX + offset
                    lastShape.CenterY = baseY
                    offset = offset + lastShape.SizeWidth + 10
                End If
            End If
            
            targetDoc.EndCommandGroup
            Application.Optimization = False
            Application.EventsEnabled = True
            Application.Refresh
            
            successCount = successCount + 1
        Else
            LogAction "Error", "Variant " & v & " failed: " & genError
        End If
    Next v
    
    If successCount = 0 Then
        MsgBoxU t("ST_GEN_FAIL") & GetLogFilePath(), vbExclamation, t("APP_TITLE")
    Else
        Dim wasUnlocked As Boolean
        wasUnlocked = (CfgGenerationCount >= 10)
        
        CfgGenerationCount = CfgGenerationCount + successCount
        SaveConfiguration
        
        ' Как только пользователь сгенерировал 10 картинок — открываем блок донатов
        If Not wasUnlocked And CfgGenerationCount >= 10 Then
            frmGenerator.UnlockDonateBlock True
        End If
    End If

ExitHandler:
    Application.Optimization = False
    Application.EventsEnabled = True
    Application.Refresh
    frmGenerator.lblStatus.Caption = t("ST_DONE") & successCount
    Exit Sub

ErrHandler:
    LogAction "Critical", Err.Description
    MsgBoxU "Error: " & Err.Description, vbCritical, t("APP_TITLE")
    Resume ExitHandler
End Sub

