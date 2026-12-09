Attribute VB_Name = "modConfig"
Option Explicit
Option Private Module

Public Const APP_VERSION As String = "1.1.0"

Public CfgLanguage As String
Public CfgCurrentVersion As String
Public CfgGitHubOwner As String
Public CfgGitHubRepo As String
Public CfgLastUpdateCheck As String
Public CfgCheckIntervalDays As Integer
Public CfgGenerationCount As Long

Public CfgDonateUrl As String
Public CfgDonateQrEnabled As Boolean
Public CfgDonateMessage As String

Public CfgProjectRoot As String
Public CfgOllamaExe As String
Public CfgOllamaModels As String
Public CfgOllamaModelName As String
Public CfgComfyBat As String
Public CfgWorkflowPath As String

Public CfgRemoveWhiteBg As Boolean
Public CfgFilterSpeckle As Integer
Public CfgCornerThreshold As Integer
Public CfgErrorThreshold As Double
Public CfgCenterlineWidth As Double

Public Const OLLAMA_URL As String = "http://127.0.0.1:11434"
Public Const COMFY_URL As String = "http://127.0.0.1:8188"

Public Function GetConfigFilePath() As String
    If CfgProjectRoot = "" Then CfgProjectRoot = "D:\Data\CorelAIGenerator"
    If Right(CfgProjectRoot, 1) = "\" Then CfgProjectRoot = Left(CfgProjectRoot, Len(CfgProjectRoot) - 1)
    GetConfigFilePath = CfgProjectRoot & "\config.ini"
End Function

Public Function GetOutputDir() As String
    GetOutputDir = CfgProjectRoot & "\output"
End Function

Public Function GetRefDir() As String
    GetRefDir = CfgProjectRoot & "\ref"
End Function

Public Function GetRefImagePath() As String
    GetRefImagePath = GetRefDir() & "\ref_style.png"
End Function

Public Function GetLogsDir() As String
    GetLogsDir = CfgProjectRoot & "\logs"
End Function

Public Function GetLogFilePath() As String
    GetLogFilePath = GetLogsDir() & "\ai_log.txt"
End Function

Public Function GetWorkflowsDir() As String
    GetWorkflowsDir = CfgProjectRoot & "\workflows"
End Function

Public Function GetComfyRootDir() As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(CfgComfyBat) Then
        GetComfyRootDir = fso.GetParentFolderName(CfgComfyBat)
    Else
        GetComfyRootDir = "D:\Data\ComfyUI_windows_portable"
    End If
End Function

Public Function GetComfyModelsDir() As String
    GetComfyModelsDir = GetComfyRootDir() & "\ComfyUI\models\diffusion_models"
End Function

Public Function GetComfyOutputDir() As String
    GetComfyOutputDir = GetComfyRootDir() & "\ComfyUI\output"
End Function

Public Sub SetDefaultConfig()
    CfgLanguage = "EN"
    If CfgProjectRoot = "" Then CfgProjectRoot = "D:\Data\CorelAIGenerator"
    CfgOllamaExe = "D:\Data\Ollama\ollama.exe"
    CfgOllamaModels = "D:\Data\Ollama\models"
    CfgOllamaModelName = "qwen2.5-coder:7b"
    CfgComfyBat = "D:\Data\ComfyUI_windows_portable\run_nvidia_gpu.bat"
    CfgWorkflowPath = CfgProjectRoot & "\workflows\flux_vector_workflow.json"
    
    CfgRemoveWhiteBg = True
    CfgFilterSpeckle = 4
    CfgCornerThreshold = 100
    CfgErrorThreshold = 1.5
    CfgCenterlineWidth = 0.5
    
    CfgCurrentVersion = APP_VERSION
    CfgGitHubOwner = "LenkovEI"
    CfgGitHubRepo = "Lenkov_AIVector"
    CfgLastUpdateCheck = ""
    CfgCheckIntervalDays = 30
    CfgGenerationCount = 0

    CfgDonateUrl = ""
    CfgDonateQrEnabled = True
    CfgDonateMessage = "Макрос сэкономил вам 15 минут рутины? Угостите автора чашкой кофе — это мотивирует выпускать новые обновления и бесплатно делиться ими с комьюнити."
End Sub

Public Sub EnsureAllFoldersExist()
    On Error Resume Next
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    CreateFolderRecursive fso, CfgProjectRoot
    CreateFolderRecursive fso, GetWorkflowsDir()
    CreateFolderRecursive fso, GetOutputDir()
    CreateFolderRecursive fso, GetRefDir()
    CreateFolderRecursive fso, GetLogsDir()
    
    Set fso = Nothing
    On Error GoTo 0
End Sub

Private Sub CreateFolderRecursive(ByVal fso As Object, ByVal folderPath As String)
    If folderPath = "" Then Exit Sub
    If fso.FolderExists(folderPath) Then Exit Sub
    Dim parent As String
    parent = fso.GetParentFolderName(folderPath)
    If parent <> "" And Not fso.FolderExists(parent) Then
        CreateFolderRecursive fso, parent
    End If
    fso.CreateFolder folderPath
End Sub

Public Sub LoadConfiguration()
    SetDefaultConfig
    EnsureAllFoldersExist
    
    Dim iniPath As String
    iniPath = GetConfigFilePath()
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(iniPath) Then
        SaveConfiguration
        Exit Sub
    End If
    
    Dim content As String
    content = ReadTextFileUTF8(iniPath)
    Dim lines() As String
    lines = Split(content, vbCrLf)
    
    Dim i As Long, eqPos As Long
    Dim key As String, sVal As String
    For i = LBound(lines) To UBound(lines)
        eqPos = InStr(1, lines(i), "=")
        If eqPos > 1 Then
            key = Trim(Left(lines(i), eqPos - 1))
            sVal = Trim(Mid(lines(i), eqPos + 1))
            Select Case key
                Case "Language": If sVal <> "" Then CfgLanguage = UCase(sVal)
                Case "ProjectRoot": If sVal <> "" Then CfgProjectRoot = sVal
                Case "OllamaExe": If sVal <> "" Then CfgOllamaExe = sVal
                Case "OllamaModels": If sVal <> "" Then CfgOllamaModels = sVal
                Case "OllamaModelName": If sVal <> "" Then CfgOllamaModelName = sVal
                Case "ComfyBat": If sVal <> "" Then CfgComfyBat = sVal
                Case "WorkflowPath": If sVal <> "" Then CfgWorkflowPath = sVal
                Case "RemoveWhiteBg": CfgRemoveWhiteBg = (LCase(sVal) = "true" Or sVal = "1")
                Case "FilterSpeckle": CfgFilterSpeckle = val(sVal)
                Case "CornerThreshold": CfgCornerThreshold = val(sVal)
                Case "ErrorThreshold": If val(Replace(sVal, ",", ".")) > 0 Then CfgErrorThreshold = val(Replace(sVal, ",", "."))
                Case "CenterlineWidth": If val(Replace(sVal, ",", ".")) > 0 Then CfgCenterlineWidth = val(Replace(sVal, ",", "."))
                Case "CurrentVersion": If sVal <> "" Then CfgCurrentVersion = sVal
                Case "GitHubOwner": If sVal <> "" Then CfgGitHubOwner = sVal
                Case "GitHubRepo": If sVal <> "" Then CfgGitHubRepo = sVal
                Case "LastUpdateCheck": CfgLastUpdateCheck = sVal
                Case "CheckIntervalDays": If val(sVal) > 0 Then CfgCheckIntervalDays = val(sVal)
                Case "GenerationCount": CfgGenerationCount = val(sVal)
                Case "DonateUrl": If sVal <> "" Then CfgDonateUrl = sVal
                Case "DonateQrEnabled": CfgDonateQrEnabled = (LCase(sVal) = "true" Or sVal = "1")
                Case "DonateMessage": If sVal <> "" Then CfgDonateMessage = sVal
            End Select
        End If
    Next i
    
    ' Принудительно актуализируем версию макроса из кода
    CfgCurrentVersion = APP_VERSION
    
    EnsureAllFoldersExist
End Sub

Public Sub SaveConfiguration()
    EnsureAllFoldersExist
    Dim iniText As String
    iniText = "[Lenkov_AIVector_Settings]" & vbCrLf & _
              "Language=" & CfgLanguage & vbCrLf & _
              "ProjectRoot=" & CfgProjectRoot & vbCrLf & _
              "OllamaExe=" & CfgOllamaExe & vbCrLf & _
              "OllamaModels=" & CfgOllamaModels & vbCrLf & _
              "OllamaModelName=" & CfgOllamaModelName & vbCrLf & _
              "ComfyBat=" & CfgComfyBat & vbCrLf & _
              "WorkflowPath=" & CfgWorkflowPath & vbCrLf & _
              "RemoveWhiteBg=" & IIf(CfgRemoveWhiteBg, "1", "0") & vbCrLf & _
              "FilterSpeckle=" & CStr(CfgFilterSpeckle) & vbCrLf & _
              "CornerThreshold=" & CStr(CfgCornerThreshold) & vbCrLf & _
              "ErrorThreshold=" & Replace(CStr(CfgErrorThreshold), ",", ".") & vbCrLf & _
              "CenterlineWidth=" & Replace(CStr(CfgCenterlineWidth), ",", ".") & vbCrLf & _
              "CurrentVersion=" & APP_VERSION & vbCrLf & _
              "GitHubOwner=" & CfgGitHubOwner & vbCrLf & _
              "GitHubRepo=" & CfgGitHubRepo & vbCrLf & _
              "LastUpdateCheck=" & CfgLastUpdateCheck & vbCrLf & _
              "CheckIntervalDays=" & CStr(CfgCheckIntervalDays) & vbCrLf & _
              "GenerationCount=" & CStr(CfgGenerationCount) & vbCrLf & _
              "DonateUrl=" & CfgDonateUrl & vbCrLf & _
              "DonateQrEnabled=" & IIf(CfgDonateQrEnabled, "1", "0") & vbCrLf & _
              "DonateMessage=" & CfgDonateMessage & vbCrLf
              
    WriteTextFileUTF8 iniText, GetConfigFilePath()
    LogAction "Config", "Settings saved to " & GetConfigFilePath()
End Sub

Public Sub LogAction(ByVal action As String, ByVal details As String)
    EnsureAllFoldersExist
    Dim fNum As Integer
    fNum = FreeFile
    On Error Resume Next
    Open GetLogFilePath() For Append As #fNum
    Print #fNum, Format(Now, "yyyy-mm-dd hh:nn:ss") & " | " & action & " | " & details
    Close #fNum
    On Error GoTo 0
End Sub

Public Sub Pause(ByVal milliseconds As Long)
    Dim t As Single, elapsed As Single
    t = Timer
    Do
        DoEvents
        elapsed = Timer - t
        If elapsed < 0 Then elapsed = elapsed + 86400
    Loop While (elapsed * 1000) < milliseconds
End Sub

Public Function ReadTextFileUTF8(ByVal filePath As String) As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.CharSet = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    ReadTextFileUTF8 = stream.ReadText
    stream.Close
    Set stream = Nothing
End Function

Public Sub WriteTextFileUTF8(ByVal content As String, ByVal filePath As String)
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
Public Sub OpenOutputFolderInExplorer()
EnsureAllFoldersExist
Shell "explorer.exe """ & GetOutputDir() & """", vbNormalFocus
End Sub
Public Sub ClearBufferAndLogs()
On Error Resume Next
Dim fso As Object
Set fso = CreateObject("Scripting.FileSystemObject")
Dim file As Object
If fso.FolderExists(GetOutputDir()) Then
For Each file In fso.GetFolder(GetOutputDir()).Files
fso.DeleteFile file.Path, True
Next file
End If
If fso.FolderExists(GetRefDir()) Then
For Each file In fso.GetFolder(GetRefDir()).Files
fso.DeleteFile file.Path, True
Next file
End If
If fso.FileExists(GetLogFilePath()) Then
fso.DeleteFile GetLogFilePath(), True
End If
EnsureAllFoldersExist
LogAction "Service", "Output buffer, references and logs cleared."
On Error GoTo 0
End Sub
Public Sub StopAIServers()
On Error Resume Next
Dim wsh As Object
Set wsh = CreateObject("WScript.Shell")
wsh.Run "taskkill /F /IM ollama.exe /T", 0, True
wsh.Run "taskkill /F /FI ""WINDOWTITLE eq ComfyUI Server*"" /T", 0, True
Set wsh = Nothing
LogAction "Service", "Ollama and ComfyUI servers stopped (VRAM released)."
End Sub
Public Function BrowseForFolderPath(ByVal title As String, ByVal initialPath As String) As String
Dim shellApp As Object, folder As Object
Set shellApp = CreateObject("Shell.Application")
Set folder = shellApp.BrowseForFolder(0, title, 0, initialPath)
If Not folder Is Nothing Then
BrowseForFolderPath = folder.Self.Path
Else
BrowseForFolderPath = ""
End If
End Function
Public Function BrowseForFilePath(ByVal filterDesc As String, ByVal filterExt As String) As String
Dim res As String
res = CorelScriptTools.GetFileBox(filterDesc & "|" & filterExt, "Select File", 0)
BrowseForFilePath = res
End Function

