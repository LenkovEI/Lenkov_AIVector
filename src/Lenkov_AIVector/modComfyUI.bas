Attribute VB_Name = "modComfyUI"
Option Explicit
Option Private Module

Public Function IsComfyRunning() As Boolean
    On Error Resume Next
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 500, 500, 1000, 1000
    http.Open "GET", COMFY_URL & "/system_stats", False
    http.Send
    IsComfyRunning = (Err.Number = 0 And http.Status = 200)
    Set http = Nothing
    On Error GoTo 0
End Function

Public Sub StartComfyServer()
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    Dim cmd As String
    cmd = "cmd.exe /c start ""ComfyUI Server"" /min /D """ & GetComfyRootDir() & """ """ & CfgComfyBat & """"
    wsh.Run cmd, 0, False
    Set wsh = Nothing
    LogAction "ComfyUI", "Команда запуска отправлена: " & cmd
End Sub

Public Function GetFilteredModels() As Collection
    Dim models As New Collection
    Dim fso As Object
    Dim folder As Object
    Dim file As Object
    
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim modelsDir As String
    modelsDir = GetComfyModelsDir()
    
    If fso.FolderExists(modelsDir) Then
        Set folder = fso.GetFolder(modelsDir)
        For Each file In folder.Files
            Dim ext As String
            ext = LCase(fso.GetExtensionName(file.Name))
            If ext = "gguf" Or ext = "safetensors" Or ext = "ckpt" Then
                models.Add file.Name
            End If
        Next file
    End If
    Set fso = Nothing
    Set GetFilteredModels = models
End Function

Public Function GetAvailableLoRAs() As Collection
    Dim loras As New Collection
    Dim fso As Object
    Dim folder As Object
    Dim file As Object
    
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim loraDir As String
    loraDir = GetComfyRootDir() & "\ComfyUI\models\loras"
    
    If fso.FolderExists(loraDir) Then
        Set folder = fso.GetFolder(loraDir)
        For Each file In folder.Files
            Dim ext As String
            ext = LCase(fso.GetExtensionName(file.Name))
            If ext = "safetensors" Or ext = "ckpt" Then
                loras.Add file.Name
            End If
        Next file
    End If
    Set fso = Nothing
    Set GetAvailableLoRAs = loras
End Function

Private Function EscapeJsonStr(ByVal text As String) As String
    Dim s As String
    s = text
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    EscapeJsonStr = s
End Function

Public Function GenerateOutputComfy(ByVal promptText As String, ByVal modelName As String, ByVal colorPrecision As Integer, _
                                    ByVal loraName As String, ByVal loraStrength As Double, ByRef outError As String) As String
    On Error GoTo ErrHandler
    
    EnsureAllFoldersExist
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    Dim activeWfPath As String
    If InStr(1, LCase(modelName), "flux1") > 0 Then
        activeWfPath = GetWorkflowsDir() & "\flux1_lora_workflow.json"
    Else
        activeWfPath = CfgWorkflowPath
    End If
    
    If Not fso.FileExists(activeWfPath) Then
        outError = "Не найден шаблон воркфлоу: " & activeWfPath
        Exit Function
    End If
    
    Dim wfJson As String
    wfJson = ReadTextFileUTF8(activeWfPath)
    
    Dim safePrompt As String
    safePrompt = EscapeJsonStr(promptText)
    wfJson = Replace(wfJson, "__POSITIVE_PROMPT__", safePrompt)
    wfJson = Replace(wfJson, "__MODEL_NAME__", EscapeJsonStr(modelName))
    
    If InStr(1, wfJson, "__LORA_NAME__") > 0 Then
        Dim lorasCol As Collection
        Set lorasCol = GetAvailableLoRAs()
        If loraName <> "" And lorasCol.Count > 0 Then
            wfJson = Replace(wfJson, "__LORA_NAME__", EscapeJsonStr(loraName))
            wfJson = Replace(wfJson, """__LORA_STRENGTH__""", Replace(CStr(loraStrength), ",", "."))
        ElseIf lorasCol.Count > 0 Then
            wfJson = Replace(wfJson, "__LORA_NAME__", EscapeJsonStr(lorasCol(1)))
            wfJson = Replace(wfJson, """__LORA_STRENGTH__""", "0.0")
        Else
            wfJson = Replace(wfJson, """model"": [""4"", 0]", """model"": [""1"", 0]")
            wfJson = Replace(wfJson, "__LORA_NAME__", "none.safetensors")
            wfJson = Replace(wfJson, """__LORA_STRENGTH__""", "0.0")
        End If
    End If
    
    Dim isCenterline As Boolean
    isCenterline = (colorPrecision = -1)
    
    ' Переключаем движок в ноде ComfyUI: autotrace_centerline (осевая линия) или vtracer (контур/цвет)
    Dim traceEngine As String
    If isCenterline Then traceEngine = "autotrace_centerline" Else traceEngine = "vtracer"
    wfJson = Replace(wfJson, "__TRACE_ENGINE__", traceEngine)
    
    Dim vtracerMode As String
    If colorPrecision = 1 Or isCenterline Then vtracerMode = "binary" Else vtracerMode = "color"
    wfJson = Replace(wfJson, "__COLOR_MODE__", vtracerMode)
    
    Dim actualPrecision As Integer
    If colorPrecision < 1 Then actualPrecision = 1 Else actualPrecision = colorPrecision
    wfJson = Replace(wfJson, """__COLOR_PRECISION__""", CStr(actualPrecision))
    wfJson = Replace(wfJson, "__COLOR_PRECISION__", CStr(actualPrecision))
    
    wfJson = Replace(wfJson, """__FILTER_SPECKLE__""", CStr(CfgFilterSpeckle))
    wfJson = Replace(wfJson, "__FILTER_SPECKLE__", CStr(CfgFilterSpeckle))
    
    wfJson = Replace(wfJson, """__CORNER_THRESHOLD__""", CStr(CfgCornerThreshold))
    wfJson = Replace(wfJson, "__CORNER_THRESHOLD__", CStr(CfgCornerThreshold))
    
    wfJson = Replace(wfJson, """__ERROR_THRESHOLD__""", Replace(CStr(CfgErrorThreshold), ",", "."))
    wfJson = Replace(wfJson, "__ERROR_THRESHOLD__", Replace(CStr(CfgErrorThreshold), ",", "."))
    
    Randomize Timer
    Dim rndSeed As String
    rndSeed = CStr(CLng((Timer * 1000) Mod 899999999) + Int(Rnd * 100000) + 100000)
    LogAction "ComfyUI Seed", "Используется уникальный seed: " & rndSeed
    
    Dim regEx As Object
    Set regEx = CreateObject("VBScript.RegExp")
    regEx.pattern = """(seed|noise_seed)""\s*:\s*\d+"
    regEx.Global = True
    wfJson = regEx.Replace(wfJson, """$1"": " & rndSeed)
    Set regEx = Nothing
    
    Dim payload As String
    payload = "{""prompt"":" & wfJson & "}"
    
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 5000, 5000, 15000, 30000
    http.Open "POST", COMFY_URL & "/prompt", True
    http.setRequestHeader "Content-Type", "application/json"
    http.Send payload
    
    Do While Not http.WaitForResponse(0.1)
        DoEvents
    Loop
    
    If http.Status <> 200 Then
        outError = "Ошибка API ComfyUI (HTTP " & http.Status & "): " & http.responseText
        Exit Function
    End If
    
    Dim resp As String
    resp = http.responseText
    Dim p1 As Long, p2 As Long, promptId As String
    p1 = InStr(1, resp, """prompt_id"":", vbTextCompare)
    
    If p1 > 0 Then
        p1 = InStr(p1 + 12, resp, """") + 1
        p2 = InStr(p1, resp, """")
        promptId = Mid(resp, p1, p2 - p1)
    Else
        outError = "Не получен prompt_id от ComfyUI"
        Exit Function
    End If
    
    LogAction "ComfyUI Queue", "Задача в очереди. ID: " & promptId
    
    Dim attempt As Integer
    Dim outFilename As String
    outFilename = ""
    
    For attempt = 1 To 360
        Pause 500
        frmGenerator.lblStatus.Caption = t("ST_GEN_SEC") & Int(attempt * 0.5) & t("ST_SEC")
        DoEvents
        
        Dim histHttp As Object
        Set histHttp = CreateObject("WinHttp.WinHttpRequest.5.1")
        histHttp.Open "GET", COMFY_URL & "/history/" & promptId, True
        histHttp.Send
        
        Do While Not histHttp.WaitForResponse(0.05)
            DoEvents
        Loop
        
        If histHttp.Status = 200 Then
            Dim histText As String
            histText = histHttp.responseText
            If InStr(1, histText, promptId, vbTextCompare) > 0 And InStr(1, histText, ".svg", vbTextCompare) > 0 Then
                Dim fnPos As Long, fnEnd As Long
                fnPos = InStr(1, histText, """filename"":", vbTextCompare) + 11
                fnPos = InStr(fnPos, histText, """") + 1
                fnEnd = InStr(fnPos, histText, """")
                outFilename = Mid(histText, fnPos, fnEnd - fnPos)
                Exit For
            End If
        End If
        Set histHttp = Nothing
    Next attempt
    
    If outFilename = "" Then
        outError = "Превышено время ожидания генерации ComfyUI."
        Exit Function
    End If
    
    Dim comfyOutPath As String
    comfyOutPath = GetComfyOutputDir() & "\" & outFilename
    
    Dim bufferFileName As String
    If isCenterline Then
        bufferFileName = "Centerline_" & Format(Now, "yyyymmdd_hhnnss") & "_" & Right("000" & CStr(Int(Rnd * 1000)), 3) & ".svg"
    Else
        bufferFileName = "Vector_" & Format(Now, "yyyymmdd_hhnnss") & "_" & Right("000" & CStr(Int(Rnd * 1000)), 3) & ".svg"
    End If
    
    Dim bufferOutPath As String
    bufferOutPath = GetOutputDir() & "\" & bufferFileName
    
    If fso.FileExists(comfyOutPath) Then
        fso.MoveFile comfyOutPath, bufferOutPath
        LogAction "Output", "Готовый SVG сохранён в папку проекта: " & bufferOutPath
    Else
        outError = "Сгенерированный SVG не найден: " & comfyOutPath
        Exit Function
    End If
    
    Set fso = Nothing
    GenerateOutputComfy = bufferOutPath
    outError = ""
    Exit Function

ErrHandler:
    outError = "Сбой ComfyUI: " & Err.Description
    GenerateOutputComfy = ""
End Function

