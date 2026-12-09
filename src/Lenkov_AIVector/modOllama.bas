Attribute VB_Name = "modOllama"
Option Explicit
Option Private Module

Public Function IsOllamaRunning() As Boolean
    On Error Resume Next
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 500, 500, 1000, 1000
    http.Open "GET", OLLAMA_URL & "/api/tags", False
    http.Send
    IsOllamaRunning = (Err.Number = 0 And http.Status = 200)
    Set http = Nothing
    On Error GoTo 0
End Function

Public Sub StartOllamaServer()
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    Dim cmd As String
    cmd = "cmd.exe /c ""set OLLAMA_HOST=127.0.0.1:11434 && set OLLAMA_MODELS=" & CfgOllamaModels & " && """ & CfgOllamaExe & """ serve"""
    wsh.Run cmd, 0, False
    Set wsh = Nothing
    LogAction "Ollama", "Команда автозапуска отправлена: " & cmd
End Sub

Public Function GetInstalledOllamaModels() As Collection
    Dim models As New Collection
    On Error Resume Next
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    Dim libDir As String
    libDir = CfgOllamaModels & "\manifests\registry.ollama.ai\library"
    
    If fso.FolderExists(libDir) Then
        Dim modelFolder As Object, tagFile As Object
        For Each modelFolder In fso.GetFolder(libDir).SubFolders
            For Each tagFile In modelFolder.Files
                models.Add modelFolder.Name & ":" & tagFile.Name
            Next tagFile
        Next modelFolder
    End If
    
    If models.Count = 0 Then
        models.Add "qwen2.5-coder:7b"
        models.Add "qwen2.5-coder:14b"
    End If
    
    Set fso = Nothing
    Set GetInstalledOllamaModels = models
End Function

Public Function TranslatePromptForFlux(ByVal ruPrompt As String, Optional ByVal styleHint As String = "", _
                                       Optional ByVal isBlackAndWhite As Boolean = False, _
                                       Optional ByVal isCenterline As Boolean = False, _
                                       Optional ByVal loraName As String = "", _
                                       Optional ByVal colorPrecision As Integer = 4) As String
    ' 1. Автоподстановка триггер-слова в зависимости от выбранной LoRA
    Dim triggerPrefix As String
    Dim lLow As String
    lLow = LCase(loraName)
    
    If InStr(1, lLow, "v3ctora") > 0 Then
        triggerPrefix = "v3ctora style, "
    ElseIf InStr(1, lLow, "singleline") > 0 Then
        triggerPrefix = "single line art, continuous one-line drawing, "
    ElseIf InStr(1, lLow, "vector-art-line") > 0 Or InStr(1, lLow, "lineart") > 0 Then
        triggerPrefix = "clean vector line art, "
    Else
        triggerPrefix = ""
    End If

    ' 2. Формируем стилевую основу под выбранный режим и количество цветов
    Dim baseStyle As String
    If isCenterline Then
        baseStyle = triggerPrefix & "Technical line art, pure vector outline style, monochrome thin uniform black lines (#000000) on pure white background (#FFFFFF), precise geometric shapes, sharp-cornered geometry, crisp vertices, uniform thin line weight, wireframe CAD blueprint aesthetic, clean edges, high contrast, strictly no solid black fills, no thick blobs, no shading, no rounded corners"
    ElseIf isBlackAndWhite Then
        baseStyle = triggerPrefix & "strictly two-tone pure black and white vector silhouette, high contrast stencil art, solid black ink shapes (#000000) isolated on pure solid white background (#FFFFFF), zero gray shades, no gradients, no shadows, clean sharp vector edges"
    ElseIf styleHint <> "" Then
        baseStyle = triggerPrefix & styleHint & "clean sharp edges"
    ElseIf colorPrecision > 1 And colorPrecision <= 3 Then
        ' Усиленный режим для 4-8 цветов: высокий контраст, крупные цветовые плашки без тёмной каши и зерна
        baseStyle = triggerPrefix & "high contrast flat vector poster art, bold distinct color blocks, simplified clean geometric shapes, bright clear separation between foreground subject and background, crisp sharp edges, zero film grain, zero VHS noise, no dark muddy shadows"
    Else
        baseStyle = triggerPrefix & "colorful vector illustration, distinct color shapes, vibrant colors, clean sharp edges, isolated on pure white background"
    End If

    LogAction "Ollama", "Проверка/запуск сервера..."

    If Not IsOllamaRunning() Then
        StartOllamaServer
        Dim i As Integer
        For i = 1 To 50
            DoEvents
            If IsOllamaRunning() Then
                LogAction "Ollama", "Сервер Ollama успешно запущен (попытка " & i & ")."
                Exit For
            End If
            Pause 200
        Next i
    End If
    
    If Not IsOllamaRunning() Then
        LogAction "Ollama Error", "Не удалось запустить Ollama. Используется прямой промт."
        TranslatePromptForFlux = ruPrompt & ", " & baseStyle
        Exit Function
    End If
    
    On Error GoTo Fallback
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 3000, 3000, 15000, 60000
    
    Dim sysInstruction As String
    If isCenterline Then
        sysInstruction = "Translate this description to English and optimize it for a MINIMALIST SINGLE-LINE TECHNICAL DRAWING / LASER ENGRAVING BLUEPRINT. " & _
                         "Remove all color/shading words and enforce: '" & baseStyle & "'. " & _
                         "Output ONLY the final English prompt without quotes or explanations: " & ruPrompt
    ElseIf isBlackAndWhite Then
        sysInstruction = "Translate this image description to English and convert it into a prompt for a STRICT BLACK AND WHITE SILHOUETTE / STENCIL vector illustration. " & _
                         "Remove any color words from the description and enforce: '" & baseStyle & "'. " & _
                         "Output ONLY the final English prompt without quotes or explanations: " & ruPrompt
    ElseIf styleHint <> "" Then
        sysInstruction = "You are an art director writing a prompt for Flux vector generator. " & _
                         "Translate the user's subject from Russian to English, AND strictly enforce the reference style, layout density, and exact percentage color proportions provided below. " & _
                         "Reference style & color area rules: [" & baseStyle & "]. " & _
                         "User subject in Russian: [" & ruPrompt & "]. " & _
                         "Output ONLY the final detailed English prompt without quotes or explanations."
    ElseIf colorPrecision > 1 And colorPrecision <= 3 Then
        sysInstruction = "Translate this scene to English and simplify it for a LIMITED-PALETTE (4 to 8 colors) HIGH-CONTRAST FLAT VECTOR POSTER. " & _
                         "Remove film grain, noise, blur, or muddy dark haze, and enforce bold contrasting color shapes: '" & baseStyle & "'. " & _
                         "Output ONLY the final English prompt without quotes or explanations: " & ruPrompt
    Else
        sysInstruction = "Translate this image description to English and optimize it for Flux vector illustration generation. " & _
                         "Incorporate these style keywords: '" & baseStyle & "'. " & _
                         "Output ONLY the final English prompt without quotes or explanations: " & ruPrompt
    End If
    
    LogAction "Ollama", "Отправка запроса в модель: " & CfgOllamaModelName
    
    Dim safePrompt As String
    safePrompt = Replace(Replace(sysInstruction, "\", "\\"), """", "\""")
    safePrompt = Replace(Replace(safePrompt, vbCrLf, " "), vbLf, " ")
    
    ' keep_alive: 0 мгновенно освобождает видеопамять RTX 4070 сразу после перевода
    Dim jsonPayload As String
    jsonPayload = "{" & _
        """model"":""" & CfgOllamaModelName & """," & _
        """prompt"":""" & safePrompt & """," & _
        """stream"":false," & _
        """keep_alive"":0," & _
        """options"":{""temperature"":0.2,""num_predict"":250}" & _
        "}"
    
    http.Open "POST", OLLAMA_URL & "/api/generate", True
    http.setRequestHeader "Content-Type", "application/json"
    http.Send jsonPayload
    
    Do While Not http.WaitForResponse(0.1)
        DoEvents
    Loop
    
    LogAction "Ollama", "Ответ получен, статус: " & http.Status
    
    If http.Status = 200 Then
        Dim resp As String
        resp = http.responseText
        Dim p1 As Long, p2 As Long
        p1 = InStr(1, resp, """response"":""", vbTextCompare)
        If p1 > 0 Then
            p1 = p1 + 12
            p2 = InStr(p1, resp, """,""done""", vbTextCompare)
            If p2 > p1 Then
                Dim translated As String
                translated = Mid(resp, p1, p2 - p1)
                translated = Replace(Replace(translated, "\n", " "), "\""", """")
                TranslatePromptForFlux = Trim(translated)
                Set http = Nothing
                Exit Function
            End If
        End If
    End If

Fallback:
    TranslatePromptForFlux = ruPrompt & ", " & baseStyle
End Function

