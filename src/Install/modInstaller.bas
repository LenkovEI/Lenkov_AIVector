Attribute VB_Name = "modInstaller"
Option Explicit
Option Private Module

' ==============================================================================
' ПЕРЕКЛЮЧАТЕЛЬ ТЕСТОВОГО РЕЖИМА
' True  = фейковая установка в песочницу %TEMP%\Lenkov_DryRun_Test\ (безопасный тест)
' False = реальная установка на компьютер (боевой режим для релиза)
' ==============================================================================
Private Const DRY_RUN_MODE As Boolean = False

' WinAPI для копирования ссылки в буфер обмена при ошибке автозагрузки
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)

' КОНСТАНТЫ ПРОЕКТА И ССЫЛКИ НА КОМПОНЕНТЫ
' ==============================================================================
Private Const GITHUB_USER As String = "LenkovEI"
Private Const GITHUB_REPO As String = "Lenkov_AIVector"
Private Const ASSET_NAME As String = "Lenkov_AIVector_Package.zip"

Private Const APP_FOLDER_NAME As String = "Lenkov_AIVector"
Private Const GMS_FILE_NAME As String = "Lenkov_AIVector.gms"
Private Const ICON_FILE_NAME As String = "icon.ico"
Private Const MACRO_ENTRY_POINT As String = "Lenkov_AIVector.modMain.ShowAIGenerator"
Private Const BUTTON_CAPTION As String = "Lenkov AI Vector"
Private Const MIN_VRAM_GB As Double = 11.5

' Ссылки и ориентировочные размеры файлов (в МБ, для расчёта прогресс-бара и ETA в окне)
Private Const URL_OLLAMA_SETUP As String = "https://ollama.com"
Private Const SIZE_OLLAMA_MB As Double = 750#
Private Const OLLAMA_MODEL As String = "qwen2.5-coder:7b"

Private Const URL_COMFY_7Z As String = "https://github.com"
Private Const SIZE_COMFY_MB As Double = 1650#
Private Const URL_7ZA_EXE As String = "https://7-zip.org"

' Основная модель Flux.2 Klein 9B Q5_K_M (7 018 699 040 байт = 6694 МБ)
Private Const URL_MODEL_FLUX2 As String = "https://huggingface.co"
Private Const FILE_MODEL_FLUX2 As String = "flux-2-klein-9b-Q5_K_M.gguf"
Private Const SIZE_FLUX2_MB As Double = 6694#

Private Const URL_MODEL_FLUX1 As String = "https://huggingface.co/city96/FLUX.1-schnell-gguf/resolve/main/flux1-schnell-Q5_K_S.gguf" ' Укажите прямую ссылку на flux1-schnell-Q5_K_S.gguf
Private Const SIZE_FLUX1_MB As Double = 8300#

Private Const URL_LORA_LINEART As String = "https://huggingface.co/HuggingRain/flux-lineart/resolve/main/lineart_flux.safetensors" ' Укажите прямую ссылку на lineart_flux.safetensors
Private Const SIZE_LORA_MB As Double = 300#

Private Const URL_NODE_GGUF As String = "https://api.github.com/repos/city96/ComfyUI-GGUF/zipball/main"
Private Const URL_NODE_TOSVG As String = "https://api.github.com/repos/Yanick112/ComfyUI-ToSVG/zipball/main"

Public InstComfyParentDir As String
Public CustomOllamaDir As String

' ==============================================================================
' ИНИЦИАЛИЗАЦИЯ И СОСТОЯНИЕ УСТАНОВКИ
' ==============================================================================
Public Sub InitInstallerDefaults()
    Dim savedDir As String, savedLang As String
    savedDir = ReadStateValue("ComfyParentDir")
    
    If DRY_RUN_MODE Then
        InstComfyParentDir = Environ("TEMP") & "\Lenkov_DryRun_Test\ComfyParent"
    ElseIf savedDir <> "" Then
        InstComfyParentDir = savedDir
    Else
        InstComfyParentDir = GetBestDefaultInstallDir()
    End If
    
    savedLang = ReadStateValue("Language")
    If savedLang <> "" Then
        InstLang = UCase(savedLang)
    Else
        On Error Resume Next
        Dim sysLocale As String
        sysLocale = LCase(CreateObject("WScript.Shell").RegRead("HKCU\Control Panel\International\LocaleName"))
        On Error GoTo 0
        
        If InStr(1, sysLocale, "ru") = 1 Then
            InstLang = "RU"
        ElseIf InStr(1, sysLocale, "zh") = 1 Then
            InstLang = "ZH"
        Else
            InstLang = "EN"
        End If
    End If
End Sub

Public Function GetLogFilePath() As String
    Dim dirPath As String
    If DRY_RUN_MODE Then
        dirPath = Environ("TEMP") & "\Lenkov_DryRun_Test"
    Else
        dirPath = GetAppDataDir()
    End If
    CreateFolderRecursive dirPath
    GetLogFilePath = dirPath & "\install_test.log"
End Function

Private Function GetAppDataDir() As String
    If DRY_RUN_MODE Then
        GetAppDataDir = Environ("TEMP") & "\Lenkov_DryRun_Test\AppData"
    Else
        GetAppDataDir = Environ("APPDATA") & "\" & APP_FOLDER_NAME
    End If
End Function

Private Function GetStateFilePath() As String
    GetStateFilePath = GetAppDataDir() & "\install_state.ini"
End Function

Public Function HasInterruptedInstall() As Boolean
    HasInterruptedInstall = (ReadStateValue("Status") = "IN_PROGRESS")
End Function

Private Sub SaveStateValue(ByVal key As String, ByVal value As String)
    On Error Resume Next
    CreateFolderRecursive GetAppDataDir()
    Dim fso As Object, content As String, lines() As String, i As Long, found As Boolean
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If fso.FileExists(GetStateFilePath()) Then
        content = ReadTextUTF8(GetStateFilePath())
        lines = Split(content, vbCrLf)
        For i = LBound(lines) To UBound(lines)
            If InStr(1, lines(i), key & "=", vbTextCompare) = 1 Then
                lines(i) = key & "=" & value
                found = True
                Exit For
            End If
        Next i
        content = Join(lines, vbCrLf)
    End If
    
    If Not found Then
        If content <> "" And Right(content, 2) <> vbCrLf Then content = content & vbCrLf
        content = content & key & "=" & value & vbCrLf
    End If
    
    WriteTextUTF8 content, GetStateFilePath()
End Sub

Private Function ReadStateValue(ByVal key As String) As String
    On Error Resume Next
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(GetStateFilePath()) Then Exit Function
    
    Dim lines() As String, i As Long
    lines = Split(ReadTextUTF8(GetStateFilePath()), vbCrLf)
    For i = LBound(lines) To UBound(lines)
        If InStr(1, lines(i), key & "=", vbTextCompare) = 1 Then
            ReadStateValue = Trim(Mid(lines(i), Len(key) + 2))
            Exit Function
        End If
    Next i
End Function

' ==============================================================================
' ПРОВЕРКА ТИПА ДИСКА (SSD / HDD) И СВОБОДНОГО МЕСТА
' ==============================================================================
Public Function GetDriveDetails(ByVal driveLetter As String, ByRef outFreeGB As Double, _
                                ByRef outIsSSD As Boolean, ByRef outTypeLabel As String) As Boolean
    On Error Resume Next
    Dim fso As Object, drv As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.DriveExists(driveLetter) Then
        GetDriveDetails = False
        Exit Function
    End If
    
    Set drv = fso.GetDrive(driveLetter)
    outFreeGB = CDbl(drv.FreeSpace) / (1024# ^ 3)
    outIsSSD = True
    outTypeLabel = "SSD / NVMe"
    
    Dim wmiStorage As Object, partitions As Object, part As Object
    Dim disks As Object, dsk As Object, diskNum As Variant
    Set wmiStorage = GetObject("winmgmts:\\.\root\Microsoft\Windows\Storage")
    
    If Not wmiStorage Is Nothing Then
        Set partitions = wmiStorage.ExecQuery("SELECT DiskNumber FROM MSFT_Partition WHERE DriveLetter = '" & Left(driveLetter, 1) & "'")
        For Each part In partitions
            diskNum = part.DiskNumber
            Set disks = wmiStorage.ExecQuery("SELECT MediaType, BusType FROM MSFT_PhysicalDisk WHERE DeviceId = '" & diskNum & "'")
            For Each dsk In disks
                If dsk.MediaType = 3 Then
                    outIsSSD = False
                    outTypeLabel = "HDD"
                ElseIf dsk.MediaType = 4 Then
                    outIsSSD = True
                    outTypeLabel = IIf(dsk.BusType = 17, "NVMe SSD", "SSD")
                End If
            Next dsk
        Next part
    End If
    
    GetDriveDetails = True
    On Error GoTo 0
End Function

Public Function GetBestDefaultInstallDir() As String
    Dim fso As Object, drv As Object
    Dim bestDrive As String, bestFreeGB As Double
    Dim freeGB As Double, isSSD As Boolean, tLabel As String
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    bestDrive = "C:"
    bestFreeGB = 0
    
    For Each drv In fso.Drives
        If drv.DriveType = 2 And drv.IsReady Then
            If GetDriveDetails(drv.driveLetter & ":", freeGB, isSSD, tLabel) Then
                If isSSD And freeGB >= 35# Then
                    If UCase(drv.driveLetter) <> "C" Then
                        GetBestDefaultInstallDir = drv.driveLetter & ":\AI_Vector"
                        Exit Function
                    ElseIf freeGB > bestFreeGB Then
                        bestFreeGB = freeGB
                        bestDrive = drv.driveLetter & ":"
                    End If
                End If
            End If
        End If
    Next drv
    
    GetBestDefaultInstallDir = bestDrive & "\AI_Vector"
End Function

' ==============================================================================
' ГЛАВНЫЙ ПРОЦЕСС УСТАНОВКИ
' ==============================================================================
Public Sub RunFullInstallation()
    On Error GoTo ErrHandler
    
    Dim fso As Object, wsh As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
Set wsh = CreateObject("WScript.Shell")
If DRY_RUN_MODE Then
frmInstaller.AppendLog "=== START DRY-RUN TEST (Selected ComfyParentDir: " & InstComfyParentDir & ", CustomOllama: " & CustomOllamaDir & ") ==="
' В тестовом режиме направляем запись файлов в безопасную песочницу, чтобы не трогать реальные папки
InstComfyParentDir = Environ("TEMP") & "\Lenkov_DryRun_Test\ComfyParent"
Else
frmInstaller.AppendLog "=== START REAL INSTALLATION ==="
End If
SaveStateValue "Status", "IN_PROGRESS"
SaveStateValue "ComfyParentDir", InstComfyParentDir
SaveStateValue "Language", InstLang
Dim appDataDir As String, gmsDir As String, comfyRoot As String
appDataDir = GetAppDataDir()
If DRY_RUN_MODE Then
gmsDir = Environ("TEMP") & "\Lenkov_DryRun_Test\GMS"
Else
gmsDir = Application.GMSManager.UserGMSPath
End If
comfyRoot = InstComfyParentDir & "\ComfyUI_windows_portable"
CreateFolderRecursive appDataDir
CreateFolderRecursive gmsDir
CreateFolderRecursive InstComfyParentDir
' --- ШАГ 1: ПРОВЕРКА GPU (5%) ---
frmInstaller.UpdateProgress 5, tr("STEP_1"), ""
Dim gpuInfo As String
If Not CheckGPU(gpuInfo) Then
frmInstaller.AppendLog "GPU check failed: " & Replace(gpuInfo, vbCrLf, " ")
MsgBoxU tr("MSG_GPU_ABORT") & vbCrLf & vbCrLf & gpuInfo, vbCritical, tr("WIN_TITLE")
Exit Sub
End If
frmInstaller.AppendLog "GPU OK: " & Replace(gpuInfo, vbCrLf, " ")
    ' --- ШАГ 2: ПОИСК / ВЫБОР / СКАЧИВАНИЕ ПАКЕТА МАКРОСА (12%) ---
    frmInstaller.UpdateProgress 10, tr("STEP_2"), ""
    Dim pkgUrl As String, tempZip As String, extractDir As String, localPkgZip As String
    tempZip = Environ("TEMP") & "\" & ASSET_NAME
    extractDir = Environ("TEMP") & "\" & APP_FOLDER_NAME & "_Pkg"
    
    If DRY_RUN_MODE Then
        Pause 400
        WriteTextUTF8 "DUMMY_GMS_MACRO_DATA", gmsDir & "\" & GMS_FILE_NAME
        WriteTextUTF8 "DUMMY_ICO_DATA", appDataDir & "\" & ICON_FILE_NAME
        CreateFolderRecursive appDataDir & "\workflows"
        WriteTextUTF8 "{""test"": true}", appDataDir & "\workflows\flux_vector_workflow.json"
        WriteTextUTF8 "{""test"": true}", appDataDir & "\workflows\flux1_lora_workflow.json"
        CreateFolderRecursive extractDir & "\custom_nodes\ComfyUI-ToSVG"
        WriteTextUTF8 "# Dummy ToSVG node", extractDir & "\custom_nodes\ComfyUI-ToSVG\__init__.py"
        frmInstaller.AppendLog "[TEST] Simulated package extraction into " & gmsDir
    Else
        If fso.FolderExists(extractDir) Then fso.DeleteFolder extractDir, True
        
        ' 1. Ищем Lenkov_AIVector_Package.zip рядом с GMS, в Загрузках или на Рабочем столе
        localPkgZip = FindLocalPackageZip(fso)
        
        ' 2. Если не найден автоматически — открываем окно ручного выбора архива
        If localPkgZip = "" Then
            frmInstaller.AppendLog "Local " & ASSET_NAME & " not found automatically. Prompting user to select..."
            Dim pickedFile As String
            pickedFile = CorelScriptTools.GetFileBox( _
                "Lenkov AI Vector Package (" & ASSET_NAME & ")|" & ASSET_NAME & "|ZIP Archives (*.zip)|*.zip", _
                tr("DLG_SELECT_PKG"), 0)
            If Trim(pickedFile) <> "" And fso.FileExists(Trim(pickedFile)) Then
                localPkgZip = Trim(pickedFile)
            End If
        End If
        
        If localPkgZip <> "" Then
            frmInstaller.AppendLog "Using local package: " & localPkgZip
            fso.CopyFile localPkgZip, tempZip, True
        Else
            ' 3. Если пользователь нажал Отмена в окне выбора — пробуем скачать с GitHub
            frmInstaller.AppendLog "Trying to download " & ASSET_NAME & " from GitHub..."
            pkgUrl = GetGitHubLatestAssetUrl(GITHUB_USER, GITHUB_REPO, ASSET_NAME)
            If pkgUrl = "" Or Not DownloadFileTLS12(pkgUrl, tempZip) Then
                PromptManualDownload ASSET_NAME, _
                                     "https://github.com" & GITHUB_USER & "/" & GITHUB_REPO & "/releases/latest", _
                                     gmsDir
                Exit Sub
            End If
        End If
        
        ExtractZipPowerShell tempZip, extractDir
        
        ' 1. Основной макрос (.gms) в папку UserGMSPath CorelDRAW
        If fso.FileExists(extractDir & "\" & GMS_FILE_NAME) Then
            fso.CopyFile extractDir & "\" & GMS_FILE_NAME, gmsDir & "\" & GMS_FILE_NAME, True
        End If
        
        ' 2. Иконка (.ico) в рабочую папку AppData
        If fso.FileExists(extractDir & "\" & ICON_FILE_NAME) Then
            fso.CopyFile extractDir & "\" & ICON_FILE_NAME, appDataDir & "\" & ICON_FILE_NAME, True
        End If
        
        ' 3. Шаблоны воркфлоу (workflows\*.json)
        If fso.FolderExists(extractDir & "\workflows") Then
            CreateFolderRecursive appDataDir & "\workflows"
            fso.CopyFolder extractDir & "\workflows\*", appDataDir & "\workflows\", True
        End If
        
        On Error Resume Next: fso.DeleteFile tempZip, True: On Error GoTo ErrHandler
        frmInstaller.AppendLog "Macro files (.gms, .ico, workflows) installed."
    End If
' --- ШАГ 3: OLLAMA И LLM-МОДЕЛЬ (15% -> 35%) ---
Dim ollamaExe As String
If DRY_RUN_MODE Then
ollamaExe = Environ("TEMP") & "\Lenkov_DryRun_Test\Ollama\ollama.exe"
ElseIf CustomOllamaDir <> "" Then
ollamaExe = CustomOllamaDir & "\ollama.exe"
Else
ollamaExe = Environ("LOCALAPPDATA") & "\Programs\Ollama\ollama.exe"
End If
If Not fso.FileExists(ollamaExe) Then
Dim ollamaSetup As String
ollamaSetup = Environ("TEMP") & "\OllamaSetup.exe"
frmInstaller.AppendLog "Downloading OllamaSetup.exe..."
If Not DownloadWithCurlHidden(URL_OLLAMA_SETUP, ollamaSetup, SIZE_OLLAMA_MB, 15, 22, tr("STEP_3_OLLAMA")) Then
PromptManualDownload "OllamaSetup.exe", URL_OLLAMA_SETUP, fso.GetParentFolderName(ollamaExe)
Exit Sub
End If
frmInstaller.UpdateProgress 23, tr("STEP_3_OLLAMA"), ""
frmInstaller.AppendLog "Installing Ollama silently..."
If DRY_RUN_MODE Then
Pause 400
CreateFolderRecursive fso.GetParentFolderName(ollamaExe)
WriteTextUTF8 "DUMMY_OLLAMA_EXE", ollamaExe
On Error Resume Next: fso.DeleteFile ollamaSetup, True: On Error GoTo ErrHandler
frmInstaller.AppendLog "[TEST] Simulated Ollama install at " & ollamaExe
Else
wsh.Run """" & ollamaSetup & """ /S", 0, True
On Error Resume Next: fso.DeleteFile ollamaSetup, True: On Error GoTo ErrHandler
If Not fso.FileExists(ollamaExe) Then
Dim stdOllama As String
stdOllama = Environ("LOCALAPPDATA") & "\Programs\Ollama\ollama.exe"
If fso.FileExists(stdOllama) Then
ollamaExe = stdOllama
Else
PromptManualDownload "OllamaSetup.exe", URL_OLLAMA_SETUP, Environ("LOCALAPPDATA") & "\Programs\Ollama"
Exit Sub
End If
End If
End If
Else
frmInstaller.AppendLog "Ollama found at " & ollamaExe & " — skipped."
End If
Dim ollamaModelsDir As String, manifestPath As String
If DRY_RUN_MODE Then
ollamaModelsDir = Environ("TEMP") & "\Lenkov_DryRun_Test\OllamaModels"
Else
ollamaModelsDir = Environ("USERPROFILE") & ".ollama\models"
End If
manifestPath = ollamaModelsDir & "\manifests\registry.ollama.ai\library\qwen2.5-coder\7b"
If Not fso.FileExists(manifestPath) Then
frmInstaller.AppendLog "Pulling Ollama model " & OLLAMA_MODEL & " (~4.7 GB)..."
If Not PullOllamaModelHidden(ollamaExe, OLLAMA_MODEL, 25, 35, tr("STEP_3_MODEL") & " " & OLLAMA_MODEL) Then
PromptManualDownload OLLAMA_MODEL & " (run in CMD: ollama pull " & OLLAMA_MODEL & ")", _
"ollama.com", _
ollamaModelsDir
Exit Sub
End If
If DRY_RUN_MODE Then
CreateFolderRecursive fso.GetParentFolderName(manifestPath)
WriteTextUTF8 "DUMMY_QWEN_MANIFEST", manifestPath
End If
Else
frmInstaller.AppendLog "Model " & OLLAMA_MODEL & " already exists — skipped."
End If
' --- ШАГ 4: COMFYUI PORTABLE (36% -> 60%) ---
Dim runBat As String
runBat = comfyRoot & "\run_nvidia_gpu.bat"
If Not fso.FileExists(runBat) Then
Dim comfy7z As String, sevenZa As String
comfy7z = Environ("TEMP") & "\ComfyUI_portable.7z"
sevenZa = Environ("TEMP") & "\7zr.exe"
frmInstaller.AppendLog "Downloading ComfyUI Portable (~1.65 GB)..."
If Not DownloadWithCurlHidden(URL_COMFY_7Z, comfy7z, SIZE_COMFY_MB, 36, 54, tr("STEP_4_DL")) Then
PromptManualDownload "ComfyUI_windows_portable_nvidia.7z", URL_COMFY_7Z, InstComfyParentDir
Exit Sub
End If
frmInstaller.UpdateProgress 55, tr("STEP_4_UNPACK"), ""
frmInstaller.AppendLog "Extracting ComfyUI Portable..."
If DRY_RUN_MODE Then
Pause 500
CreateFolderRecursive comfyRoot
WriteTextUTF8 "@echo off" & vbCrLf & "echo DUMMY_COMFY_RUN", runBat
On Error Resume Next: fso.DeleteFile comfy7z, True: On Error GoTo ErrHandler
frmInstaller.AppendLog "[TEST] Simulated ComfyUI extraction to " & comfyRoot
Else
If Not fso.FileExists(sevenZa) Then DownloadFileTLS12 URL_7ZA_EXE, sevenZa
wsh.Run """" & sevenZa & """ x """ & comfy7z & """ -o""" & InstComfyParentDir & """ -y", 0, True
On Error Resume Next: fso.DeleteFile comfy7z, True: On Error GoTo ErrHandler
If Not fso.FileExists(runBat) Then
PromptManualDownload "ComfyUI_windows_portable_nvidia.7z", URL_COMFY_7Z, InstComfyParentDir
Exit Sub
End If
End If
Else
frmInstaller.AppendLog "ComfyUI Portable already installed — skipped."
End If
    ' --- ШАГ 5: КАСТОМНЫЕ НОДЫ, PYTHON-ЗАВИСИМОСТИ И МОДЕЛИ FLUX (61% -> 90%) ---
    Dim diffModelsDir As String, lorasDir As String, customNodesDir As String
    Dim pyExe As String
    diffModelsDir = comfyRoot & "\ComfyUI\models\diffusion_models"
    lorasDir = comfyRoot & "\ComfyUI\models\loras"
    customNodesDir = comfyRoot & "\ComfyUI\custom_nodes"
    pyExe = comfyRoot & "\python_embeded\python.exe"
    
    CreateFolderRecursive diffModelsDir
    CreateFolderRecursive lorasDir
    CreateFolderRecursive customNodesDir
    
    ' 5.1 Кастомная нода ComfyUI-GGUF + установка её requirements.txt
    If Not InstallCustomNodeFromGitHub(URL_NODE_GGUF, "comfyui-gguf", customNodesDir & "\ComfyUI-GGUF", pyExe, 62) Then
        PromptManualDownload "ComfyUI-GGUF", URL_NODE_GGUF, customNodesDir
        Exit Sub
    End If
    
    ' 5.2 Копирование авторской ноды ComfyUI-ToSVG из распакованного пакета (если ещё не скопирована)
    If Not fso.FolderExists(customNodesDir & "\ComfyUI-ToSVG") Then
        If fso.FolderExists(extractDir & "\custom_nodes\ComfyUI-ToSVG") Then
            fso.CopyFolder extractDir & "\custom_nodes\ComfyUI-ToSVG", customNodesDir & "\ComfyUI-ToSVG", True
            frmInstaller.AppendLog "Custom node ComfyUI-ToSVG copied from package."
        End If
    End If
    
    ' Установка Python-библиотек для векторизации и центральной линии (vtracer, pyautotrace, scikit-image, scipy)
    If Not DRY_RUN_MODE And fso.FileExists(pyExe) Then
        frmInstaller.UpdateProgress 63, tr("STEP_5_NODE") & " (vtracer / autotrace)...", ""
        frmInstaller.AppendLog "Installing vtracer, pyautotrace, scikit-image, scipy..."
        wsh.Run """" & pyExe & """ -m pip install -q vtracer pyautotrace scikit-image scipy", 0, True
        frmInstaller.AppendLog "Vectorization Python libraries installed."
    End If
    
    ' 5.3 Модель 1: flux-2-klein-9b-Q5_K_M.gguf (6.69 ГБ)
    Dim mFlux2Path As String
    mFlux2Path = diffModelsDir & "\" & FILE_MODEL_FLUX2
    If Not IsFileValid(mFlux2Path, 104857600) Then
        frmInstaller.AppendLog "Downloading " & FILE_MODEL_FLUX2 & " (~6.7 GB)..."
        If Not DownloadWithCurlHidden(URL_MODEL_FLUX2, mFlux2Path, SIZE_FLUX2_MB, 64, 77, tr("STEP_5_FLUX2")) Or Not IsFileValid(mFlux2Path, 104857600) Then
            PromptManualDownload FILE_MODEL_FLUX2, URL_MODEL_FLUX2, diffModelsDir
            Exit Sub
        End If
    Else
        frmInstaller.AppendLog "Model " & FILE_MODEL_FLUX2 & " already exists — skipped."
    End If
    
    ' 5.4 Модель 2: flux1-schnell-Q5_K_S.gguf (8.3 ГБ)
    Dim mFlux1Path As String
    mFlux1Path = diffModelsDir & "\flux1-schnell-Q5_K_S.gguf"
    If Not IsFileValid(mFlux1Path, 104857600) Then
        frmInstaller.AppendLog "Downloading flux1-schnell-Q5_K_S.gguf (~8.3 GB)..."
        If Not DownloadWithCurlHidden(URL_MODEL_FLUX1, mFlux1Path, SIZE_FLUX1_MB, 78, 88, tr("STEP_5_FLUX1")) Or Not IsFileValid(mFlux1Path, 104857600) Then
            PromptManualDownload "flux1-schnell-Q5_K_S.gguf", URL_MODEL_FLUX1, diffModelsDir
            Exit Sub
        End If
    Else
        frmInstaller.AppendLog "Model flux1-schnell-Q5_K_S.gguf already exists — skipped."
    End If
    
    ' 5.5 Модель 3: lineart_flux.safetensors (300 МБ)
    Dim mLoraPath As String
    mLoraPath = lorasDir & "\lineart_flux.safetensors"
    If Not IsFileValid(mLoraPath, 10485760) Then
        frmInstaller.AppendLog "Downloading lineart_flux.safetensors (~300 MB)..."
        If Not DownloadWithCurlHidden(URL_LORA_LINEART, mLoraPath, SIZE_LORA_MB, 88, 91, tr("STEP_5_LORA")) Or Not IsFileValid(mLoraPath, 10485760) Then
            PromptManualDownload "lineart_flux.safetensors", URL_LORA_LINEART, lorasDir
            Exit Sub
        End If
    Else
        frmInstaller.AppendLog "LoRA lineart_flux.safetensors already exists — skipped."
    End If
' --- ШАГ 6: ГЕНЕРАЦИЯ CONFIG.INI (95%) ---
frmInstaller.UpdateProgress 95, tr("STEP_6"), ""
WriteInitialConfig appDataDir, ollamaExe, ollamaModelsDir, runBat
frmInstaller.AppendLog "config.ini saved at " & appDataDir & "\config.ini"
' --- ШАГ 7: ЗАГРУЗКА МАКРОСА И СОЗДАНИЕ КНОПКИ В CORELDRAW (100%) ---
frmInstaller.UpdateProgress 98, tr("STEP_7"), ""
If DRY_RUN_MODE Then
frmInstaller.AppendLog "[TEST] Simulated GMS project load (skipped loading dummy .gms)."
Else
On Error Resume Next
Application.GMSManager.Projects.Load gmsDir & "" & GMS_FILE_NAME
On Error GoTo ErrHandler
End If
CreateMacroButton appDataDir & "" & ICON_FILE_NAME
SaveStateValue "Status", "COMPLETED"
frmInstaller.UpdateProgress 100, tr("STEP_DONE"), tr("MSG_DONE")
frmInstaller.AppendLog "=== INSTALLATION COMPLETED SUCCESSFULLY ==="
MsgBoxU tr("MSG_DONE") & IIf(DRY_RUN_MODE, vbCrLf & vbCrLf & "[TEST LOG]: " & GetLogFilePath(), ""), vbInformation, tr("WIN_TITLE")
Exit Sub
ErrHandler:
frmInstaller.AppendLog "ERROR: " & Err.Description
MsgBoxU "Error: " & Err.Description & vbCrLf & tr("WARN_RESUME"), vbExclamation, tr("WIN_TITLE")
End Sub
' ==============================================================================
' ПРЕДУПРЕЖДЕНИЕ ДЛЯ РУЧНОГО СКАЧИВАНИЯ ПРИ СБОЕ СЕТИ
' ==============================================================================
Private Sub PromptManualDownload(ByVal itemName As String, ByVal downloadUrl As String, ByVal targetFolder As String)
CreateFolderRecursive targetFolder
SetClipboardText downloadUrl
frmInstaller.AppendLog "MANUAL DOWNLOAD REQUIRED: " & itemName
frmInstaller.AppendLog "Target folder: " & targetFolder
frmInstaller.AppendLog "Link copied to clipboard: " & downloadUrl
frmInstaller.UpdateProgress 0, tr("MANUAL_TITLE") & ": " & itemName, tr("WARN_RESUME")
Dim msg As String
msg = Replace(tr("MANUAL_BODY"), "{0}", itemName)
msg = Replace(msg, "{1}", downloadUrl)
msg = Replace(msg, "{2}", targetFolder)
If MsgBoxU(msg, vbExclamation + vbYesNo, tr("MANUAL_TITLE")) = vbYes Then
Shell "explorer.exe """ & targetFolder & """", vbNormalFocus
End If
End Sub
' ==============================================================================
' СКРЫТОЕ СКАЧИВАНИЕ ЧЕРЕЗ CURL С МОНИТОРИНГОМ ПРОГРЕССА В ОКНЕ ФОРМЫ
' ==============================================================================
Private Function DownloadWithCurlHidden(ByVal url As String, ByVal destPath As String, _
ByVal expectedSizeMB As Double, _
ByVal startPct As Integer, ByVal endPct As Integer, _
ByVal stepLabel As String) As Boolean
On Error GoTo ErrCurl
Dim fso As Object, wsh As Object
Set fso = CreateObject("Scripting.FileSystemObject")
Set wsh = CreateObject("WScript.Shell")
CreateFolderRecursive fso.GetParentFolderName(destPath)
If DRY_RUN_MODE Then
Dim simStep As Integer, simMB As Double, simPct As Integer, simEta As String
For simStep = 1 To 4
Pause 300
simMB = (expectedSizeMB * simStep) / 4#
simPct = startPct + Int((endPct - startPct) * (simStep / 4#))
simEta = Replace(tr("ETA_FMT"), "{0}", Format(simMB, "0.0"))
simEta = Replace(simEta, "{1}", Format(expectedSizeMB, "0"))
simEta = Replace(simEta, "{2}", "48.2")
simEta = Replace(simEta, "{3}", FormatSeconds(4 - simStep))
frmInstaller.UpdateProgress simPct, "[TEST] " & stepLabel & " [" & (simStep * 25) & "%]", simEta
Next simStep
WriteTextUTF8 "DUMMY_BINARY_FILE_FOR_TESTING_" & String(512, "0"), destPath
frmInstaller.AppendLog "[TEST] Simulated download complete -> " & destPath
DownloadWithCurlHidden = True
Exit Function
End If
Dim markerFile As String
markerFile = destPath & ".done"
If fso.FileExists(markerFile) Then fso.DeleteFile markerFile, True
Dim cmd As String
cmd = "cmd /c curl -s -L -C - --retry 5 """ & url & """ -o """ & destPath & """ && echo ok > """ & markerFile & """"
wsh.Run cmd, 0, False
Dim prevBytes As Double, curBytes As Double
Dim curMB As Double, speedMBs As Double, pctFile As Double, uiPct As Integer
Dim etaSec As Long, etaStr As String
If fso.FileExists(destPath) Then prevBytes = CDbl(fso.GetFile(destPath).Size)
Do While Not fso.FileExists(markerFile)
Pause 1000
DoEvents
If fso.FileExists(destPath) Then
curBytes = CDbl(fso.GetFile(destPath).Size)
Else
curBytes = 0
End If
curMB = curBytes / 1048576#
speedMBs = (curBytes - prevBytes) / 1048576#
prevBytes = curBytes
If expectedSizeMB > 0 Then
pctFile = curMB / expectedSizeMB
If pctFile > 0.99 Then pctFile = 0.99
Else
pctFile = 0.5
End If
uiPct = startPct + Int((endPct - startPct) * pctFile)
If speedMBs > 0.05 And expectedSizeMB > curMB Then
etaSec = CLng((expectedSizeMB - curMB) / speedMBs)
etaStr = Replace(tr("ETA_FMT"), "{0}", Format(curMB, "0.0"))
etaStr = Replace(etaStr, "{1}", Format(expectedSizeMB, "0"))
etaStr = Replace(etaStr, "{2}", Format(speedMBs, "0.1"))
etaStr = Replace(etaStr, "{3}", FormatSeconds(etaSec))
Else
etaStr = Format(curMB, "0.0") & " / " & Format(expectedSizeMB, "0") & " MB..."
End If
frmInstaller.UpdateProgress uiPct, stepLabel & " [" & Int(pctFile * 100) & "%]", etaStr
If Not IsProcessRunning("curl.exe") And Not fso.FileExists(markerFile) Then
Exit Do
End If
Loop
If fso.FileExists(markerFile) Then
fso.DeleteFile markerFile, True
DownloadWithCurlHidden = True
Else
DownloadWithCurlHidden = False
End If
Exit Function
ErrCurl:
DownloadWithCurlHidden = False
End Function
Private Function PullOllamaModelHidden(ByVal ollamaExe As String, ByVal modelName As String, _
ByVal startPct As Integer, ByVal endPct As Integer, _
ByVal stepLabel As String) As Boolean
On Error GoTo ErrPull
Dim fso As Object, wsh As Object
Set fso = CreateObject("Scripting.FileSystemObject")
Set wsh = CreateObject("WScript.Shell")
If DRY_RUN_MODE Then
Dim s As Integer, etaSim As String
For s = 1 To 3
Pause 300
etaSim = Replace(tr("ETA_FMT"), "{0}", Format((4700# * s) / 3#, "0"))
etaSim = Replace(etaSim, "{1}", "4700")
etaSim = Replace(etaSim, "{2}", "52.0")
etaSim = Replace(etaSim, "{3}", FormatSeconds(3 - s))
frmInstaller.UpdateProgress startPct + Int((endPct - startPct) * (s / 3#)), "[TEST] " & stepLabel & " [" & (s * 33) & "%]", etaSim
Next s
frmInstaller.AppendLog "[TEST] Simulated Ollama pull complete: " & modelName
PullOllamaModelHidden = True
Exit Function
End If
Dim markerFile As String
markerFile = Environ("TEMP") & "\ollama_pull.done"
If fso.FileExists(markerFile) Then fso.DeleteFile markerFile, True
Dim cmd As String
cmd = "cmd /c """"" & ollamaExe & """ pull " & modelName & """ && echo ok > """ & markerFile & """"
wsh.Run cmd, 0, False
Dim blobsDir As String
blobsDir = Environ("USERPROFILE") & ".ollama\models\blobs"
Dim prevSize As Double, curSize As Double, speedMBs As Double
Dim pctEst As Double, uiPct As Integer, etaSec As Long, etaStr As String
Const EXPECTED_QWEN_MB As Double = 4700#
prevSize = GetFolderSizeMB(blobsDir)
Do While Not fso.FileExists(markerFile)
Pause 1500
DoEvents
curSize = GetFolderSizeMB(blobsDir)
speedMBs = (curSize - prevSize) / 1.5
prevSize = curSize
pctEst = curSize / EXPECTED_QWEN_MB
If pctEst > 0.99 Then pctEst = 0.99
uiPct = startPct + Int((endPct - startPct) * pctEst)
If speedMBs > 0.05 And EXPECTED_QWEN_MB > curSize Then
etaSec = CLng((EXPECTED_QWEN_MB - curSize) / speedMBs)
etaStr = Replace(tr("ETA_FMT"), "{0}", Format(curSize, "0"))
etaStr = Replace(etaStr, "{1}", Format(EXPECTED_QWEN_MB, "0"))
etaStr = Replace(etaStr, "{2}", Format(speedMBs, "0.1"))
etaStr = Replace(etaStr, "{3}", FormatSeconds(etaSec))
Else
etaStr = Format(curSize, "0") & " / ~4700 MB..."
End If
frmInstaller.UpdateProgress uiPct, stepLabel & " [" & Int(pctEst * 100) & "%]", etaStr
If Not IsProcessRunning("ollama.exe") And Not fso.FileExists(markerFile) Then
Exit Do
End If
Loop
If fso.FileExists(markerFile) Then
fso.DeleteFile markerFile, True
PullOllamaModelHidden = True
Else
PullOllamaModelHidden = False
End If
Exit Function
ErrPull:
PullOllamaModelHidden = False
End Function
' ==============================================================================
' ДЕИНСТАЛЛЯЦИЯ КОМПОНЕНТОВ С КОМПЬЮТЕРА
' ==============================================================================
Public Sub RunFullUninstallation(ByVal removeHeavyAI As Boolean)
On Error Resume Next
Dim fso As Object, wsh As Object
Set fso = CreateObject("Scripting.FileSystemObject")
Set wsh = CreateObject("WScript.Shell")
frmInstaller.AppendLog "=== START UNINSTALLATION (removeHeavyAI=" & removeHeavyAI & ") ==="
frmInstaller.UpdateProgress 15, "Stopping AI servers...", ""
If DRY_RUN_MODE Then
frmInstaller.AppendLog "[TEST] Simulated stopping AI servers."
Else
wsh.Run "taskkill /F /IM ollama.exe /T", 0, True
wsh.Run "taskkill /F /FI ""WINDOWTITLE eq ComfyUI Server*"" /T", 0, True
frmInstaller.AppendLog "AI servers stopped."
End If
frmInstaller.UpdateProgress 35, "Removing toolbar button...", ""
RemoveMacroButton
frmInstaller.AppendLog "Toolbar button removed."
frmInstaller.UpdateProgress 55, "Removing .gms macro file...", ""
Dim gmsPath As String
If DRY_RUN_MODE Then
gmsPath = Environ("TEMP") & "\Lenkov_DryRun_Test\GMS" & GMS_FILE_NAME
Else
gmsPath = Application.GMSManager.UserGMSPath & "" & GMS_FILE_NAME
Dim proj As Object
For Each proj In Application.GMSManager.Projects
If LCase(proj.Name) = "lenkov_aivector" Then
proj.Unload
Exit For
End If
Next proj
End If
If fso.FileExists(gmsPath) Then
fso.DeleteFile gmsPath, True
frmInstaller.AppendLog "Macro deleted: " & gmsPath
End If
frmInstaller.UpdateProgress 75, "Removing settings & workflows...", ""
Dim appDir As String
appDir = GetAppDataDir()
If fso.FolderExists(appDir) Then
fso.DeleteFolder appDir, True
frmInstaller.AppendLog "AppData folder deleted: " & appDir
End If
If removeHeavyAI Then
frmInstaller.UpdateProgress 90, "Removing ComfyUI, models & Ollama...", ""
Dim comfyRoot As String
comfyRoot = InstComfyParentDir & "\ComfyUI_windows_portable"
If fso.FolderExists(comfyRoot) Then
fso.DeleteFolder comfyRoot, True
frmInstaller.AppendLog "ComfyUI & models deleted: " & comfyRoot
End If
If DRY_RUN_MODE Then
Dim testSandbox As String
testSandbox = Environ("TEMP") & "\Lenkov_DryRun_Test"
If fso.FolderExists(testSandbox & "\ComfyParent") Then fso.DeleteFolder testSandbox & "\ComfyParent", True
If fso.FolderExists(testSandbox & "\GMS") Then fso.DeleteFolder testSandbox & "\GMS", True
If fso.FolderExists(testSandbox & "\Ollama") Then fso.DeleteFolder testSandbox & "\Ollama", True
If fso.FolderExists(testSandbox & "\OllamaModels") Then fso.DeleteFolder testSandbox & "\OllamaModels", True
frmInstaller.AppendLog "[TEST] Sandbox folders removed."
Else
Dim ollamaUninst As String
ollamaUninst = Environ("LOCALAPPDATA") & "\Programs\Ollama\unins000.exe"
If fso.FileExists(ollamaUninst) Then
wsh.Run """" & ollamaUninst & """ /SILENT", 0, True
frmInstaller.AppendLog "Ollama uninstalled."
End If
Dim ollamaDir As String
ollamaDir = Environ("LOCALAPPDATA") & "\Programs\Ollama"
If fso.FolderExists(ollamaDir) Then fso.DeleteFolder ollamaDir, True
End If
End If
frmInstaller.UpdateProgress 100, tr("MSG_UNINST_DONE"), tr("MSG_UNINST_DONE")
frmInstaller.AppendLog "=== UNINSTALL COMPLETED ==="
MsgBoxU tr("MSG_UNINST_DONE"), vbInformation, tr("BTN_UNINSTALL")
On Error GoTo 0
End Sub
' ==============================================================================
' ИНТЕГРАЦИЯ И УДАЛЕНИЕ КНОПКИ В CORELDRAW
' ==============================================================================
Private Sub CreateMacroButton(ByVal iconIcoPath As String)
Const MACRO_CATEGORY_GUID As String = "2cc24a3e-fe24-4708-9a74-9c75406eebcd"
On Error GoTo ErrBtn
Dim cmdBar As Object, ctl As Object, existingCtl As Object
Set cmdBar = Application.FrameWork.CommandBars("Standard")
For Each existingCtl In cmdBar.Controls
If existingCtl.Caption = BUTTON_CAPTION Or existingCtl.DescriptionText = MACRO_ENTRY_POINT Then
If Not DRY_RUN_MODE And Dir(iconIcoPath) <> "" Then existingCtl.SetCustomIcon iconIcoPath
frmInstaller.AppendLog "Button updated on Standard toolbar."
Exit Sub
End If
Next existingCtl
Set ctl = cmdBar.Controls.AddCustomButton(MACRO_CATEGORY_GUID, MACRO_ENTRY_POINT, cmdBar.Controls.Count + 1, False)
If Not ctl Is Nothing Then
ctl.Caption = BUTTON_CAPTION
ctl.DescriptionText = MACRO_ENTRY_POINT
ctl.ToolTipText = "Lenkov AI Vector"
If Not DRY_RUN_MODE And Dir(iconIcoPath) <> "" Then
ctl.SetCustomIcon iconIcoPath
End If
frmInstaller.AppendLog "Button added to Standard toolbar."
End If
Exit Sub
ErrBtn:
frmInstaller.AppendLog "Button warning: " & Err.Description
End Sub
Private Sub RemoveMacroButton()
On Error Resume Next
Dim cmdBar As Object, i As Long
Set cmdBar = Application.FrameWork.CommandBars("Standard")
For i = cmdBar.Controls.Count To 1 Step -1
If cmdBar.Controls(i).Caption = BUTTON_CAPTION Or cmdBar.Controls(i).DescriptionText = MACRO_ENTRY_POINT Then
cmdBar.Controls(i).Delete
End If
Next i
On Error GoTo 0
End Sub
' ==============================================================================
' ГЕНЕРАЦИЯ CONFIG.INI И ПРОВЕРКА GPU (ЧЕРЕЗ NVIDIA-SMI + WMI)
' ==============================================================================
Private Sub WriteInitialConfig(ByVal appDataDir As String, ByVal ollamaExe As String, _
ByVal ollamaModels As String, ByVal comfyBat As String)
    Dim macroLang As String
    macroLang = UCase(Trim(InstLang))
    If macroLang <> "RU" And macroLang <> "ZH" Then macroLang = "EN"
Dim iniText As String
iniText = "[Lenkov_AIVector_Settings]" & vbCrLf & _
"Language=" & macroLang & vbCrLf & _
"ProjectRoot=" & appDataDir & vbCrLf & _
"OllamaExe=" & ollamaExe & vbCrLf & _
"OllamaModels=" & ollamaModels & vbCrLf & _
"OllamaModelName=" & OLLAMA_MODEL & vbCrLf & _
"ComfyBat=" & comfyBat & vbCrLf & _
"WorkflowPath=" & appDataDir & "\workflows\flux_vector_workflow.json" & vbCrLf & _
"RemoveWhiteBg=1" & vbCrLf & _
"FilterSpeckle=4" & vbCrLf & _
"CornerThreshold=100" & vbCrLf & _
"ErrorThreshold=1.5" & vbCrLf & _
"CenterlineWidth=0.5" & vbCrLf & _
"CurrentVersion=1.1.0" & vbCrLf & _
"GitHubOwner=" & GITHUB_USER & vbCrLf & _
"GitHubRepo=" & GITHUB_REPO & vbCrLf
WriteTextUTF8 iniText, appDataDir & "\config.ini"
End Sub
Public Function CheckGPU(ByRef outGpuDescription As String) As Boolean
On Error Resume Next
Dim wsh As Object, fso As Object, tmpOut As String, cmd As String
Set wsh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
outGpuDescription = ""
tmpOut = Environ("TEMP") & "\nv_gpu_check.txt"
If fso.FileExists(tmpOut) Then fso.DeleteFile tmpOut, True
cmd = "cmd /c nvidia-smi --query-gpu=name,memory.total --format=csv,noheader,nounits > """ & tmpOut & """ 2>nul"
wsh.Run cmd, 0, True
If fso.FileExists(tmpOut) Then
Dim rawText As String, lines() As String, parts() As String, i As Long
Dim gpuName As String, vramMB As Double, vramGB As Double, foundSuitable As Boolean
rawText = Trim(ReadTextUTF8(tmpOut))
fso.DeleteFile tmpOut, True
If rawText <> "" Then
lines = Split(rawText, vbLf)
For i = LBound(lines) To UBound(lines)
If InStr(1, lines(i), ",") > 0 Then
parts = Split(Replace(lines(i), vbCr, ""), ",")
gpuName = Trim(parts(0))
vramMB = Val(Trim(parts(1)))
vramGB = Round(vramMB / 1024#, 1)
outGpuDescription = outGpuDescription & gpuName & " (" & vramGB & " GB)" & vbCrLf
If InStr(1, gpuName, "NVIDIA", vbTextCompare) > 0 And vramGB >= MIN_VRAM_GB Then
foundSuitable = True
End If
End If
Next i
If outGpuDescription <> "" Then
CheckGPU = foundSuitable
Exit Function
End If
End If
End If
Dim wmi As Object, gpus As Object, gpu As Object
Set wmi = GetObject("winmgmts:\.\root\cimv2")
Set gpus = wmi.ExecQuery("SELECT Name FROM Win32_VideoController")
For Each gpu In gpus
outGpuDescription = outGpuDescription & gpu.Name & vbCrLf
If InStr(1, gpu.Name, "NVIDIA", vbTextCompare) > 0 Then
CheckGPU = True
Exit Function
End If
Next gpu
If outGpuDescription = "" Then outGpuDescription = "GPU not detected."
CheckGPU = False
On Error GoTo 0
End Function
' ==============================================================================
' СЕТЕВЫЕ И СИСТЕМНЫЕ УТИЛИТЫ
' ==============================================================================
Private Function GetGitHubLatestAssetUrl(ByVal user As String, ByVal repo As String, ByVal assetName As String) As String
Dim http As Object, apiUrl As String, responseText As String
Dim searchPattern As String, posStart As Long, posEnd As Long
apiUrl = "https://github.com" & user & "/" & repo & "/releases/latest"
On Error GoTo ErrHandler
Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
http.Option(9) = 2048
http.Open "GET", apiUrl, False
http.SetRequestHeader "User-Agent", "Lenkov-AIVector-Installer"
http.Send
If http.Status = 200 Then
responseText = http.responseText
searchPattern = """browser_download_url"":"""
posStart = InStr(1, responseText, searchPattern, vbTextCompare)
Do While posStart > 0
posStart = posStart + Len(searchPattern)
posEnd = InStr(posStart, responseText, """")
Dim foundUrl As String
foundUrl = Mid(responseText, posStart, posEnd - posStart)
If Right(LCase(foundUrl), Len(assetName)) = LCase(assetName) Then
GetGitHubLatestAssetUrl = foundUrl
Exit Function
End If
posStart = InStr(posEnd, responseText, searchPattern, vbTextCompare)
Loop
End If
ErrHandler:
GetGitHubLatestAssetUrl = ""
End Function
Private Function DownloadFileTLS12(ByVal fileUrl As String, ByVal savePath As String) As Boolean
Dim http As Object, stream As Object
On Error GoTo ErrHandler
Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
http.Option(9) = 2048
http.Option(6) = True
http.Open "GET", fileUrl, False
http.SetRequestHeader "User-Agent", "Lenkov-AIVector-Installer"
http.Send
If http.Status = 200 Then
Set stream = CreateObject("ADODB.Stream")
stream.Type = 1
stream.Open
stream.Write http.ResponseBody
stream.SaveToFile savePath, 2
stream.Close
DownloadFileTLS12 = True
End If
ErrHandler:
End Function
Private Function IsProcessRunning(ByVal procName As String) As Boolean
On Error Resume Next
Dim wmi As Object, procs As Object
Set wmi = GetObject("winmgmts:\.\root\cimv2")
Set procs = wmi.ExecQuery("SELECT Name FROM Win32_Process WHERE Name = '" & procName & "'")
IsProcessRunning = (procs.Count > 0)
On Error GoTo 0
End Function
Private Function GetFolderSizeMB(ByVal folderPath As String) As Double
On Error Resume Next
Dim fso As Object
Set fso = CreateObject("Scripting.FileSystemObject")
If fso.FolderExists(folderPath) Then
GetFolderSizeMB = CDbl(fso.GetFolder(folderPath).Size) / 1048576#
End If
On Error GoTo 0
End Function
Private Function FormatSeconds(ByVal totalSec As Long) As String
If totalSec < 60 Then
FormatSeconds = totalSec & " s"
Else
FormatSeconds = (totalSec \ 60) & " m " & (totalSec Mod 60) & " s"
End If
End Function
Private Sub Pause(ByVal ms As Long)
Dim t As Single, el As Single
t = Timer
Do
DoEvents
el = Timer - t
If el < 0 Then el = el + 86400
Loop While (el * 1000) < ms
End Sub
Private Function IsFileValid(ByVal filePath As String, ByVal minBytes As Double) As Boolean
On Error Resume Next
If DRY_RUN_MODE Then minBytes = 10
Dim fso As Object
Set fso = CreateObject("Scripting.FileSystemObject")
If fso.FileExists(filePath) Then
If CDbl(fso.GetFile(filePath).Size) >= minBytes Then IsFileValid = True
End If
On Error GoTo 0
End Function
Private Sub ExtractZipPowerShell(ByVal zipPath As String, ByVal destFolder As String)
Dim wsh As Object, psCmd As String
CreateFolderRecursive destFolder
Set wsh = CreateObject("WScript.Shell")
psCmd = "powershell -NoProfile -ExecutionPolicy Bypass -Command " & _
"""Unblock-File -Path '" & zipPath & "'; Expand-Archive -Path '" & zipPath & "' -DestinationPath '" & destFolder & "' -Force"""
wsh.Run psCmd, 0, True
End Sub
Public Sub CreateFolderRecursive(ByVal folderPath As String)
If folderPath = "" Then Exit Sub
Dim fso As Object
Set fso = CreateObject("Scripting.FileSystemObject")
If fso.FolderExists(folderPath) Then Exit Sub
Dim parent As String
parent = fso.GetParentFolderName(folderPath)
If parent <> "" And Not fso.FolderExists(parent) Then CreateFolderRecursive parent
fso.CreateFolder folderPath
End Sub
Public Function BrowseFolder(ByVal title As String, ByVal initPath As String) As String
Dim shellApp As Object, folder As Object
Set shellApp = CreateObject("Shell.Application")
Set folder = shellApp.BrowseForFolder(0, title, 0, initPath)
If Not folder Is Nothing Then BrowseFolder = folder.Self.Path
End Function
Private Sub SetClipboardText(ByVal sText As String)
On Error Resume Next
Dim hMem As LongPtr, lpMem As LongPtr, byteLen As LongPtr
byteLen = (Len(sText) + 1) * 2
hMem = GlobalAlloc(&H2, byteLen)
If hMem = 0 Then Exit Sub
lpMem = GlobalLock(hMem)
If lpMem = 0 Then Exit Sub
CopyMemory lpMem, StrPtr(sText), byteLen
GlobalUnlock hMem
If OpenClipboard(0) <> 0 Then
EmptyClipboard
SetClipboardData 13, hMem
CloseClipboard
End If
On Error GoTo 0
End Sub
Private Function ReadTextUTF8(ByVal filePath As String) As String
Dim stream As Object
Set stream = CreateObject("ADODB.Stream")
stream.Type = 2
stream.CharSet = "utf-8"
stream.Open
stream.LoadFromFile filePath
ReadTextUTF8 = stream.ReadText
stream.Close
End Function
Private Sub WriteTextUTF8(ByVal content As String, ByVal filePath As String)
Dim utf8Stream As Object, binStream As Object
Set utf8Stream = CreateObject("ADODB.Stream")
utf8Stream.Type = 2
utf8Stream.CharSet = "utf-8"
utf8Stream.Open
utf8Stream.WriteText content
utf8Stream.Position = 3
Set binStream = CreateObject("ADODB.Stream")
binStream.Type = 1
binStream.Open
utf8Stream.CopyTo binStream
binStream.SaveToFile filePath, 2
binStream.Close
utf8Stream.Close
End Sub
Private Function InstallCustomNodeFromGitHub(ByVal zipBallUrl As String, ByVal folderMatchMask As String, _
                                             ByVal targetNodeDir As String, ByVal pyExe As String, _
                                             ByVal progressPct As Integer) As Boolean
    On Error GoTo ErrNode
    Dim fso As Object, wsh As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set wsh = CreateObject("WScript.Shell")
    
    Dim nodeDisplayName As String
    nodeDisplayName = fso.GetFileName(targetNodeDir)
    
    If fso.FolderExists(targetNodeDir) Then
        frmInstaller.AppendLog "Custom node " & nodeDisplayName & " already exists — skipped."
        InstallCustomNodeFromGitHub = True
        Exit Function
    End If
    
    frmInstaller.UpdateProgress progressPct, tr("STEP_5_NODE") & " (" & nodeDisplayName & ")...", ""
    
    If DRY_RUN_MODE Then
        Pause 250
        CreateFolderRecursive targetNodeDir
        WriteTextUTF8 "# Dummy node: " & nodeDisplayName, targetNodeDir & "\__init__.py"
        frmInstaller.AppendLog "[TEST] Simulated install of " & nodeDisplayName
        InstallCustomNodeFromGitHub = True
        Exit Function
    End If
    
    Dim tmpZip As String, tmpExtract As String, subFld As Object, movedOk As Boolean
    tmpZip = Environ("TEMP") & "\" & nodeDisplayName & ".zip"
    tmpExtract = Environ("TEMP") & "\" & nodeDisplayName & "_Extract"
    
    If fso.FolderExists(tmpExtract) Then fso.DeleteFolder tmpExtract, True
    
    If Not DownloadFileTLS12(zipBallUrl, tmpZip) Then
        InstallCustomNodeFromGitHub = False
        Exit Function
    End If
    
    ExtractZipPowerShell tmpZip, tmpExtract
    
    movedOk = False
    If fso.FolderExists(tmpExtract) Then
        For Each subFld In fso.GetFolder(tmpExtract).SubFolders
            If InStr(1, LCase(subFld.Name), LCase(folderMatchMask)) > 0 Then
                fso.MoveFolder subFld.Path, targetNodeDir
                movedOk = True
                Exit For
            End If
        Next subFld
    End If
    
    On Error Resume Next
    fso.DeleteFile tmpZip, True
    fso.DeleteFolder tmpExtract, True
    On Error GoTo ErrNode
    
    If Not movedOk Then
        InstallCustomNodeFromGitHub = False
        Exit Function
    End If
    
    frmInstaller.AppendLog "Custom node " & nodeDisplayName & " installed."
    
    ' Установка requirements.txt во встроенный Python ComfyUI
    Dim reqTxt As String
    reqTxt = targetNodeDir & "\requirements.txt"
    If fso.FileExists(pyExe) And fso.FileExists(reqTxt) Then
        frmInstaller.AppendLog "Installing pip requirements for " & nodeDisplayName & "..."
        wsh.Run """" & pyExe & """ -m pip install -q -r """ & reqTxt & """", 0, True
    End If
    
    InstallCustomNodeFromGitHub = True
    Exit Function

ErrNode:
    InstallCustomNodeFromGitHub = False
End Function
Private Function FindLocalPackageZip(ByVal fso As Object) As String
    On Error Resume Next
    Dim wsh As Object, userProfile As String
    Set wsh = CreateObject("WScript.Shell")
    userProfile = wsh.ExpandEnvironmentStrings("%USERPROFILE%")
    
    Dim searchRoots(0 To 3) As String
    searchRoots(0) = Application.GMSManager.UserGMSPath
    searchRoots(1) = Application.GMSManager.gmsPath
    searchRoots(2) = userProfile & "\Downloads"
    searchRoots(3) = userProfile & "\Desktop"
    
    Dim i As Integer, foundPath As String
    For i = 0 To 3
        foundPath = SearchZipInFolder(fso, searchRoots(i), 2)
        If foundPath <> "" Then
            FindLocalPackageZip = foundPath
            Exit Function
        End If
    Next i
End Function

Private Function SearchZipInFolder(ByVal fso As Object, ByVal dirPath As String, ByVal depth As Integer) As String
    On Error Resume Next
    If dirPath = "" Or Not fso.FolderExists(dirPath) Then Exit Function
    If Right(dirPath, 1) = "\" Then dirPath = Left(dirPath, Len(dirPath) - 1)
    
    Dim candidate As String
    candidate = dirPath & "\" & ASSET_NAME
    If fso.FileExists(candidate) Then
        SearchZipInFolder = candidate
        Exit Function
    End If
    
    If depth > 0 Then
        Dim subFld As Object
        For Each subFld In fso.GetFolder(dirPath).SubFolders
            candidate = SearchZipInFolder(fso, subFld.Path, depth - 1)
            If candidate <> "" Then
                SearchZipInFolder = candidate
                Exit Function
            End If
        Next subFld
    End If
End Function

