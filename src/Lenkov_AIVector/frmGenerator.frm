VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmGenerator 
   Caption         =   "Lenkov_AIVector"
   ClientHeight    =   9030.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8625.001
   OleObjectBlob   =   "frmGenerator.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmGenerator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function FindWindowA Lib "user32" _
    (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr

Private Declare PtrSafe Function SetWindowTextW Lib "user32" _
    (ByVal hwnd As LongPtr, ByVal lpString As LongPtr) As Long


Private Sub UserForm_Initialize()
    LoadConfiguration
    
    ' Заполняем выбор языка на вкладке Настройки (через ChrW$ для защиты иероглифов при копировании)
    With Me.cmbLanguage
        .Clear
        .AddItem "English"
        .AddItem "Русский"
        .AddItem ChrW$(&H4E2D) & ChrW$(&H6587) & " (" & ChrW$(&H7B80) & ChrW$(&H4F53) & ")"
        Select Case UCase(Trim(CfgLanguage))
            Case "RU": .ListIndex = 1
            Case "ZH": .ListIndex = 2
            Case Else: .ListIndex = 0
        End Select
    End With
    
    Me.txtVariants.text = "1"
    Me.txtLoRAStrength.text = "0.85"
    
    ' Блок донатов скрыт, пока пользователь не сгенерирует 10 картинок
    Me.fraDonate.Visible = (CfgGenerationCount >= 10)
    
    ApplyLanguageToUI
    RefreshModelsList
    RefreshLoRAList
    PopulateSettingsTab
End Sub

Public Sub ApplyLanguageToUI()
        Dim fullTitle As String
    fullTitle = t("APP_TITLE") & " v" & APP_VERSION
    Me.Caption = fullTitle
    
    Dim hwnd As LongPtr
    hwnd = FindWindowA("ThunderDFrame", Me.Caption)
    If hwnd <> 0 Then
        SetWindowTextW hwnd, StrPtr(fullTitle)
    End If
    
    Me.MultiPage1.Pages(0).Caption = t("TAB_GEN")
    Me.MultiPage1.Pages(1).Caption = t("TAB_SET")
    
    Me.btnHelp.Caption = t("BTN_HELP")
    Me.btnClose.Caption = t("BTN_CLOSE")
    
    ' === Вкладка 1: Генерация ===
    Me.Label1.Caption = t("LBL_PRESET")
    Me.Label2.Caption = t("LBL_PROMPT")
    Me.Label3.Caption = t("LBL_MODEL")
    Me.btnRefreshModels.Caption = t("BTN_REFRESH")
    Me.Label12.Caption = t("LBL_LORA")
    Me.Label13.Caption = t("LBL_LORA_STR")
    Me.Label4.Caption = t("LBL_COLORS")
    Me.Label5.Caption = t("LBL_COLOR_MODE")
    Me.Label6.Caption = t("LBL_VARIANTS")
    Me.chkUseSelection.Caption = t("CHK_SELECTION")
    Me.btnGenerate.Caption = t("BTN_GENERATE")
    
    ' === Вкладка 2: Настройки ===
    Me.lblLanguage.Caption = t("LBL_LANG")
    Me.Label8.Caption = t("LBL_OLLAMA_MODEL")
    Me.chkRemoveWhiteBg.Caption = t("CHK_REMOVE_BG")
    Me.Label9.Caption = t("LBL_SPECKLE")
    Me.Label10.Caption = t("LBL_CORNER")
    Me.Label14.Caption = t("LBL_ERR_THRESH")
    Me.Label15.Caption = t("LBL_LINE_WIDTH")
    
    Me.btnSaveSettings.Caption = t("BTN_SAVE")
    Me.btnOpenOutput.Caption = t("BTN_OPEN_OUT")
    Me.btnClearLogs.Caption = t("BTN_CLEAR")
    Me.btnStopServers.Caption = t("BTN_STOP")
    Me.btnCheckUpdate.Caption = t("UPD_CHECK_NOW")
    Me.lblStatus.Caption = t("ST_READY")
    
    ' === Блок поддержки проекта (появляется после 10 генераций) ===
    Me.fraDonate.Visible = (CfgGenerationCount >= 10)
    If Me.fraDonate.Visible Then
        Me.fraDonate.Caption = t("DONATE_TITLE")
        Me.btnDonateOpen.Caption = t("DONATE_OPEN")
        Me.btnDonateCopy.Caption = t("DONATE_COPY")
        LoadDonateBlock
    End If
    
    ' Перезаполняем списки пресетов и режимов на выбранном языке
    Dim prevPreset As Integer, prevColor As Integer, prevSpace As Integer
    prevPreset = IIf(Me.cmbPreset.ListIndex >= 0, Me.cmbPreset.ListIndex, 0)
    prevColor = IIf(Me.cmbColors.ListIndex >= 0, Me.cmbColors.ListIndex, 3)
    prevSpace = IIf(Me.cmbColorMode.ListIndex >= 0, Me.cmbColorMode.ListIndex, 0)
    
    With Me.cmbPreset
        .Clear
        .AddItem t("PR_0")
        .AddItem t("PR_1")
        .AddItem t("PR_2")
        .AddItem t("PR_3")
        .AddItem t("PR_4")
        .ListIndex = prevPreset
    End With
    
    With Me.cmbColors
        .Clear
        .AddItem t("CL_0")
        .AddItem t("CL_1")
        .AddItem t("CL_2")
        .AddItem t("CL_3")
        .AddItem t("CL_4")
        .AddItem t("CL_5")
        .AddItem t("CL_6")
        .ListIndex = prevColor
    End With
    
    With Me.cmbColorMode
        .Clear
        .AddItem t("CM_0")
        .AddItem t("CM_1")
        .ListIndex = prevSpace
    End With
    
    UpdateModeHint
End Sub

Public Sub UnlockDonateBlock(Optional ByVal switchToTab As Boolean = True)
    Me.fraDonate.Visible = True
    Me.fraDonate.Caption = t("DONATE_TITLE")
    Me.btnDonateOpen.Caption = t("DONATE_OPEN")
    Me.btnDonateCopy.Caption = t("DONATE_COPY")
    LoadDonateBlock
    If switchToTab Then
        Me.MultiPage1.Value = 1
    End If
End Sub

Private Sub UpdateModeHint()
    Select Case Me.cmbColors.ListIndex
        Case 6: Me.Label16.Caption = t("HINT_CENTER")
        Case 0: Me.Label16.Caption = t("HINT_2COL")
        Case 1, 2: Me.Label16.Caption = t("HINT_LOWCOL")
        Case Else: Me.Label16.Caption = t("HINT_HIGHCOL")
    End Select
End Sub

Private Sub cmbLanguage_Click()
    Select Case Me.cmbLanguage.ListIndex
        Case 1: CfgLanguage = "RU"
        Case 2: CfgLanguage = "ZH"
        Case Else: CfgLanguage = "EN"
    End Select
    ApplyLanguageToUI
    RefreshLoRAList
End Sub

Private Sub btnHelp_Click()
    frmHelp.Show vbModal
    ' Синхронизируем язык в основном окне, если пользователь переключил его в справке
    Select Case UCase(Trim(CfgLanguage))
        Case "RU": Me.cmbLanguage.ListIndex = 1
        Case "ZH": Me.cmbLanguage.ListIndex = 2
        Case Else: Me.cmbLanguage.ListIndex = 0
    End Select
    ApplyLanguageToUI
End Sub

Private Sub RefreshLoRAList()
    Me.cmbLoRA.Clear
    Me.cmbLoRA.AddItem t("LORA_NONE")
    
    Dim loras As Collection
    Set loras = GetAvailableLoRAs()
    Dim l As Variant
    For Each l In loras
        Me.cmbLoRA.AddItem l
    Next l
    Me.cmbLoRA.ListIndex = 0
End Sub

Private Sub cmbColors_Click()
    ApplyColorsPreset
End Sub

Private Sub cmbColors_Change()
    ApplyColorsPreset
End Sub

Private Sub ApplyColorsPreset()
    UpdateModeHint
    
    Dim mIdx As Integer
    
    If Me.cmbColors.ListIndex = 6 Then ' Режим: Центральная линия (Лазер / Гравировка)
        Dim i As Integer
        For i = 1 To Me.cmbLoRA.ListCount - 1
            If InStr(1, LCase(Me.cmbLoRA.List(i)), "lineart_flux") > 0 Then
                Me.cmbLoRA.ListIndex = i
                Me.txtLoRAStrength.text = "0.90"
                Exit For
            End If
        Next i
        
        For mIdx = 0 To Me.cmbModel.ListCount - 1
            If InStr(1, LCase(Me.cmbModel.List(mIdx)), "flux1-schnell") > 0 Then
                Me.cmbModel.ListIndex = mIdx
                Exit For
            End If
        Next mIdx
        
        On Error Resume Next
        Me.txtCornerThreshold.text = "100"
        Me.txtErrorThreshold.text = "1.5"
        If val(Replace(Me.txtCenterlineWidth.text, ",", ".")) <= 0 Then
            Me.txtCenterlineWidth.text = "0.5"
        End If
        On Error GoTo 0
    Else
        For mIdx = 0 To Me.cmbModel.ListCount - 1
            If LCase(Me.cmbModel.List(mIdx)) = "flux-2-klein-9b-q5_k_m.gguf" Or _
               LCase(Me.cmbModel.List(mIdx)) = "flux-2-klein-9b-fp8.gguf" Then
                Me.cmbModel.ListIndex = mIdx
                Exit For
            End If
        Next mIdx
        
        If Me.cmbLoRA.ListCount > 0 Then
            Me.cmbLoRA.ListIndex = 0
        End If
        Me.txtLoRAStrength.text = "0.85"
        
        On Error Resume Next
        Me.txtCornerThreshold.text = "60"
        On Error GoTo 0
    End If
End Sub

Private Sub LoadDonateBlock()
    If CfgGenerationCount < 10 Then
        Me.fraDonate.Visible = False
        Exit Sub
    End If
    
    On Error Resume Next
    With Me.lblDonateHint
        .Caption = t("DONATE_QR_HINT")
        .Font.Name = "Microsoft YaHei"
        .Font.Size = 9
        .Font.Bold = True
        .ForeColor = RGB(20, 20, 20)
        .WordWrap = True
    End With

    With Me.lblDonateUrl
        .Caption = GetDonateUrl()
        .Font.Name = "Segoe UI"
        .Font.Size = 10
        .Font.Bold = True
        .Font.Underline = True
        .ForeColor = RGB(0, 102, 204)
    End With
    On Error GoTo 0

    On Error GoTo PicErr
    Dim qrFile As String
    qrFile = DownloadDonateQRCode()

    If qrFile <> "" Then
        Me.imgDonateQR.Picture = LoadPicture(qrFile)
        Me.imgDonateQR.PictureSizeMode = fmPictureSizeModeStretch
        Me.imgDonateQR.BorderStyle = fmBorderStyleSingle
        Me.imgDonateQR.Visible = True
        Me.Repaint
    End If
    Exit Sub

PicErr:
    LogAction "QR LoadPicture Error", Err.Description
End Sub

Private Sub lblDonateUrl_Click()
    OpenDonateLink
End Sub

Private Sub btnDonateOpen_Click()
    OpenDonateLink
End Sub

Private Sub btnDonateCopy_Click()
    CopyDonateLink
End Sub

Private Sub btnCheckUpdate_Click()
    CheckForUpdates True
End Sub

Private Sub PopulateSettingsTab()
    Me.txtProjectRoot.text = CfgProjectRoot
    Me.txtOllamaExe.text = CfgOllamaExe
    Me.txtOllamaModels.text = CfgOllamaModels
    Me.txtComfyBat.text = CfgComfyBat
    Me.txtWorkflowPath.text = CfgWorkflowPath
    
    Me.chkRemoveWhiteBg.Value = CfgRemoveWhiteBg
    Me.txtFilterSpeckle.text = CStr(CfgFilterSpeckle)
    Me.txtCornerThreshold.text = CStr(CfgCornerThreshold)
    
    On Error Resume Next
    Me.txtErrorThreshold.text = Replace(CStr(CfgErrorThreshold), ",", ".")
    Me.txtCenterlineWidth.text = Replace(CStr(CfgCenterlineWidth), ",", ".")
    On Error GoTo 0
    
    Me.cmbOllamaModel.Clear
    Dim oModels As Collection
    Set oModels = GetInstalledOllamaModels()
    Dim m As Variant, idx As Integer, selIdx As Integer
    idx = 0: selIdx = 0
    For Each m In oModels
        Me.cmbOllamaModel.AddItem m
        If LCase(CStr(m)) = LCase(CfgOllamaModelName) Then selIdx = idx
        idx = idx + 1
    Next m
    If Me.cmbOllamaModel.ListCount > 0 Then Me.cmbOllamaModel.ListIndex = selIdx
    
    If CfgGenerationCount >= 10 Then
        LoadDonateBlock
    End If
End Sub

Private Sub RefreshModelsList()
    Me.cmbModel.Clear
    DoEvents
    
    Dim models As Collection
    Set models = GetFilteredModels()
    
    If models.Count > 0 Then
        Dim m As Variant
        Dim idx As Integer, defaultIdx As Integer
        idx = 0: defaultIdx = 0
        
        For Each m In models
            Me.cmbModel.AddItem m
            If LCase(CStr(m)) = "flux-2-klein-9b-q5_k_m.gguf" Or _
LCase(CStr(m)) = "flux-2-klein-9b-fp8.gguf" Then
defaultIdx = idx
End If
idx = idx + 1
Next m
Me.cmbModel.ListIndex = defaultIdx
Me.lblStatus.Caption = t("ST_READY")
Else
Me.cmbModel.AddItem t("ST_NO_MODELS")
Me.lblStatus.Caption = t("ST_NO_MODELS")
End If
End Sub
Private Sub btnRefreshModels_Click()
RefreshModelsList
RefreshLoRAList
End Sub
Private Sub cmbPreset_Click()
ApplyPresetText
End Sub
Private Sub ApplyPresetText()
Select Case Me.cmbPreset.ListIndex
Case 0: Me.txtPrompt.text = t("PR_TXT_0")
Case 1: Me.txtPrompt.text = t("PR_TXT_1")
Case 2: Me.txtPrompt.text = t("PR_TXT_2")
Case 3: Me.txtPrompt.text = t("PR_TXT_3")
Case 4
Me.txtPrompt.text = t("PR_TXT_4")
Me.cmbColors.ListIndex = 6
End Select
On Error Resume Next
Me.txtPrompt.SetFocus
Me.txtPrompt.SelStart = Len(Me.txtPrompt.text)
On Error GoTo 0
End Sub
Private Sub btnGenerate_Click()
If Trim(Me.txtPrompt.text) = "" Then
MsgBoxU t("MSG_NO_PROMPT"), vbExclamation, t("APP_TITLE")
Exit Sub
End If
If Me.cmbModel.ListIndex < 0 Or Me.cmbModel.text = t("ST_NO_MODELS") Then
MsgBoxU t("ST_NO_MODELS"), vbExclamation, t("APP_TITLE")
Exit Sub
End If
Dim variants As Integer
variants = val(Me.txtVariants.text)
If variants < 1 Then variants = 1
On Error Resume Next
CfgFilterSpeckle = val(Me.txtFilterSpeckle.text)
CfgCornerThreshold = val(Me.txtCornerThreshold.text)
If val(Replace(Me.txtErrorThreshold.text, ",", ".")) > 0 Then
CfgErrorThreshold = val(Replace(Me.txtErrorThreshold.text, ",", "."))
If CfgErrorThreshold > 1.8 Then
CfgCornerThreshold = 70
Else
CfgCornerThreshold = 105
End If
End If
If val(Replace(Me.txtCenterlineWidth.text, ",", ".")) > 0 Then
CfgCenterlineWidth = val(Replace(Me.txtCenterlineWidth.text, ",", "."))
End If
On Error GoTo 0
Dim colorPrecision As Integer
Select Case Me.cmbColors.ListIndex
Case 0: colorPrecision = 1  ' 2 цвета (Ч/Б силуэт)
Case 1: colorPrecision = 2  ' 4 цвета
Case 2: colorPrecision = 3  ' 8 цветов
Case 3: colorPrecision = 4  ' 16 цветов
Case 4: colorPrecision = 5  ' 32 цвета
Case 5: colorPrecision = 7  ' 64 цвета
Case 6: colorPrecision = -1 ' Центральная линия (AutoTrace)
Case Else: colorPrecision = 4
End Select
Dim useCMYK As Boolean
useCMYK = (Me.cmbColorMode.ListIndex = 0)
Dim selectedLoRA As String
If Me.cmbLoRA.ListIndex <= 0 Then selectedLoRA = "" Else selectedLoRA = Me.cmbLoRA.text
Dim loraStrength As Double
loraStrength = val(Replace(Me.txtLoRAStrength.text, ",", "."))
If loraStrength < 0 Then loraStrength = 0
If loraStrength > 1.5 Then loraStrength = 1.5
Me.btnGenerate.Enabled = False
ExecuteGeneration Me.txtPrompt.text, Me.cmbModel.text, variants, _
Me.chkUseSelection.Value, colorPrecision, useCMYK, selectedLoRA, loraStrength
Me.btnGenerate.Enabled = True
End Sub
Private Sub btnBrowseRoot_Click()
Dim p As String
p = BrowseForFolderPath("Select Project Root Folder", Me.txtProjectRoot.text)
If p <> "" Then
Me.txtProjectRoot.text = p
Me.txtWorkflowPath.text = p & "\workflows\flux_vector_workflow.json"
End If
End Sub
Private Sub btnBrowseOllama_Click()
Dim f As String
f = BrowseForFilePath("Ollama Executable (.exe)", ".exe")
If f <> "" Then Me.txtOllamaExe.text = f
End Sub
Private Sub btnBrowseOllamaModels_Click()
Dim p As String
p = BrowseForFolderPath("Select Ollama Models Folder", Me.txtOllamaModels.text)
If p <> "" Then
Me.txtOllamaModels.text = p
CfgOllamaModels = p
PopulateSettingsTab
End If
End Sub
Private Sub btnBrowseComfy_Click()
Dim f As String
f = BrowseForFilePath("ComfyUI Startup Script (.bat)", ".bat")
If f <> "" Then Me.txtComfyBat.text = f
End Sub
Private Sub btnBrowseWorkflow_Click()
Dim f As String
f = BrowseForFilePath("ComfyUI Workflow (.json)", ".json")
If f <> "" Then Me.txtWorkflowPath.text = f
End Sub
Private Sub btnSaveSettings_Click()
Select Case Me.cmbLanguage.ListIndex
Case 1: CfgLanguage = "RU"
Case 2: CfgLanguage = "ZH"
Case Else: CfgLanguage = "EN"
End Select
CfgProjectRoot = Trim(Me.txtProjectRoot.text)
CfgOllamaExe = Trim(Me.txtOllamaExe.text)
CfgOllamaModels = Trim(Me.txtOllamaModels.text)
If Me.cmbOllamaModel.text <> "" Then CfgOllamaModelName = Me.cmbOllamaModel.text
CfgComfyBat = Trim(Me.txtComfyBat.text)
CfgWorkflowPath = Trim(Me.txtWorkflowPath.text)
CfgRemoveWhiteBg = Me.chkRemoveWhiteBg.Value
Dim sp As Integer
sp = val(Me.txtFilterSpeckle.text)
If sp < 0 Then sp = 0
If sp > 128 Then sp = 128
CfgFilterSpeckle = sp
Dim ct As Integer
ct = val(Me.txtCornerThreshold.text)
If ct < 0 Then ct = 0
If ct > 180 Then ct = 180
CfgCornerThreshold = ct
On Error Resume Next
Dim et As Double
et = val(Replace(Me.txtErrorThreshold.text, ",", "."))
If et < 0.2 Then et = 0.2
If et > 10# Then et = 10#
CfgErrorThreshold = et
Dim cw As Double
cw = val(Replace(Me.txtCenterlineWidth.text, ",", "."))
If cw <= 0 Then cw = 0.5
CfgCenterlineWidth = cw
On Error GoTo 0
SaveConfiguration
ApplyLanguageToUI
RefreshModelsList
RefreshLoRAList
Me.lblStatus.Caption = t("ST_SAVED")
MsgBoxU t("ST_SAVED"), vbInformation, t("APP_TITLE")
End Sub
Private Sub btnOpenOutput_Click()
OpenOutputFolderInExplorer
End Sub
Private Sub btnClearLogs_Click()
If MsgBoxU(t("MSG_CONFIRM_CLEAR"), vbQuestion + vbYesNo, t("APP_TITLE")) = vbYes Then
ClearBufferAndLogs
Me.lblStatus.Caption = "OK"
End If
End Sub
Private Sub btnStopServers_Click()
StopAIServers
Me.lblStatus.Caption = t("MSG_STOPPED")
MsgBoxU t("MSG_STOPPED"), vbInformation, t("APP_TITLE")
End Sub
Private Sub btnClose_Click()
Unload Me
End Sub

