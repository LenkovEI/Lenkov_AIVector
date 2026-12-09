VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPathSetup 
   Caption         =   "UserForm1"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmPathSetup.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmPathSetup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents optExisting As MSForms.OptionButton
Attribute optExisting.VB_VarHelpID = -1
Private WithEvents optNewInstall As MSForms.OptionButton
Attribute optNewInstall.VB_VarHelpID = -1

Private WithEvents txtOllamaDir As MSForms.TextBox
Attribute txtOllamaDir.VB_VarHelpID = -1
Private WithEvents btnBrowseOllama As MSForms.CommandButton
Attribute btnBrowseOllama.VB_VarHelpID = -1
Private WithEvents txtComfyDir As MSForms.TextBox
Attribute txtComfyDir.VB_VarHelpID = -1
Private WithEvents btnBrowseComfy As MSForms.CommandButton
Attribute btnBrowseComfy.VB_VarHelpID = -1

Private WithEvents txtTargetDir As MSForms.TextBox
Attribute txtTargetDir.VB_VarHelpID = -1
Private WithEvents btnBrowseTarget As MSForms.CommandButton
Attribute btnBrowseTarget.VB_VarHelpID = -1
Private WithEvents btnDefaultTarget As MSForms.CommandButton
Attribute btnDefaultTarget.VB_VarHelpID = -1

Private WithEvents btnContinue As MSForms.CommandButton
Attribute btnContinue.VB_VarHelpID = -1
Private WithEvents btnCancel As MSForms.CommandButton
Attribute btnCancel.VB_VarHelpID = -1

Private lblHeader As MSForms.Label
Private lblOllama As MSForms.Label
Private lblComfy As MSForms.Label
Private lblTarget As MSForms.Label
Private lblDiskInfo As MSForms.Label

Public UserConfirmed As Boolean

Private Sub UserForm_Initialize()
    Me.Width = 450
    Me.Height = 320
    Me.Caption = tr("SETUP_WIN_TITLE")
    UserConfirmed = False
    
    BuildControls
    
    ' Автопоиск уже установленных программ
    Dim defOllama As String, defComfy As String
    defOllama = Environ("LOCALAPPDATA") & "\Programs\Ollama"
    If Dir(defOllama & "\ollama.exe") <> "" Then
        txtOllamaDir.Text = defOllama
    Else
        txtOllamaDir.Text = ""
    End If
    
    If Dir(InstComfyParentDir & "\ComfyUI_windows_portable\run_nvidia_gpu.bat") <> "" Then
        txtComfyDir.Text = InstComfyParentDir & "\ComfyUI_windows_portable"
    Else
        txtComfyDir.Text = ""
    End If
    
    ' Подбор лучшего SSD-диска по умолчанию
    txtTargetDir.Text = GetBestDefaultInstallDir()
    
    If txtOllamaDir.Text <> "" Or txtComfyDir.Text <> "" Then
        optExisting.value = True
    Else
        optNewInstall.value = True
    End If
    
    UpdateModeState
    EvaluateSelectedDisk
End Sub

Private Sub BuildControls()
    Set lblHeader = Me.Controls.Add("Forms.Label.1", "lblHeader", True)
    lblHeader.Move 12, 10, 420, 24
    lblHeader.Font.Name = "Segoe UI"
    lblHeader.Font.Size = 9
    lblHeader.Font.Bold = True
    lblHeader.Caption = tr("SETUP_SUBTITLE")
    
    ' Вариант 1: Программы уже установлены
    Set optExisting = Me.Controls.Add("Forms.OptionButton.1", "optExisting", True)
    optExisting.Move 12, 38, 420, 18
    optExisting.Font.Name = "Segoe UI"
    optExisting.Font.Bold = True
    optExisting.Caption = tr("OPT_EXISTING")
    
    Set lblOllama = Me.Controls.Add("Forms.Label.1", "lblOllama", True)
    lblOllama.Move 26, 60, 130, 16
    lblOllama.Font.Name = "Segoe UI"
    lblOllama.Caption = tr("LBL_OLLAMA_PATH")
    
    Set txtOllamaDir = Me.Controls.Add("Forms.TextBox.1", "txtOllamaDir", True)
    txtOllamaDir.Move 160, 58, 232, 18
    txtOllamaDir.Font.Name = "Segoe UI"
    
    Set btnBrowseOllama = Me.Controls.Add("Forms.CommandButton.1", "btnBrowseOllama", True)
    btnBrowseOllama.Move 396, 58, 30, 18
    btnBrowseOllama.Caption = "..."
    
    Set lblComfy = Me.Controls.Add("Forms.Label.1", "lblComfy", True)
    lblComfy.Move 26, 84, 130, 16
    lblComfy.Font.Name = "Segoe UI"
    lblComfy.Caption = tr("LBL_COMFY_PATH")
    
    Set txtComfyDir = Me.Controls.Add("Forms.TextBox.1", "txtComfyDir", True)
    txtComfyDir.Move 160, 82, 232, 18
    txtComfyDir.Font.Name = "Segoe UI"
    
    Set btnBrowseComfy = Me.Controls.Add("Forms.CommandButton.1", "btnBrowseComfy", True)
    btnBrowseComfy.Move 396, 82, 30, 18
    btnBrowseComfy.Caption = "..."
    
    ' Вариант 2: Новая установка / выбор диска
    Set optNewInstall = Me.Controls.Add("Forms.OptionButton.1", "optNewInstall", True)
    optNewInstall.Move 12, 114, 420, 18
    optNewInstall.Font.Name = "Segoe UI"
    optNewInstall.Font.Bold = True
    optNewInstall.Caption = tr("OPT_NEW_INSTALL")
    
    Set lblTarget = Me.Controls.Add("Forms.Label.1", "lblTarget", True)
    lblTarget.Move 26, 136, 400, 16
    lblTarget.Font.Name = "Segoe UI"
    lblTarget.Caption = tr("LBL_TARGET_DRIVE")
    
    Set txtTargetDir = Me.Controls.Add("Forms.TextBox.1", "txtTargetDir", True)
    txtTargetDir.Move 26, 154, 286, 20
    txtTargetDir.Font.Name = "Segoe UI"
    
    Set btnBrowseTarget = Me.Controls.Add("Forms.CommandButton.1", "btnBrowseTarget", True)
    btnBrowseTarget.Move 316, 154, 30, 20
    btnBrowseTarget.Caption = "..."
    
    Set btnDefaultTarget = Me.Controls.Add("Forms.CommandButton.1", "btnDefaultTarget", True)
    btnDefaultTarget.Move 350, 154, 76, 20
    btnDefaultTarget.Font.Name = "Segoe UI"
    btnDefaultTarget.Font.Size = 8
    btnDefaultTarget.Caption = tr("BTN_DEFAULT")
    
    ' Статус диска (SSD / HDD и свободные ГБ)
    Set lblDiskInfo = Me.Controls.Add("Forms.Label.1", "lblDiskInfo", True)
    lblDiskInfo.Move 26, 182, 400, 56
    lblDiskInfo.Font.Name = "Segoe UI"
    lblDiskInfo.Font.Size = 8.5
    
    ' Кнопки Продолжить / Отмена
    Set btnContinue = Me.Controls.Add("Forms.CommandButton.1", "btnContinue", True)
    btnContinue.Move 210, 252, 115, 24
    btnContinue.Font.Name = "Segoe UI"
    btnContinue.Font.Bold = True
    btnContinue.Caption = tr("BTN_CONTINUE")
    
    Set btnCancel = Me.Controls.Add("Forms.CommandButton.1", "btnCancel", True)
    btnCancel.Move 332, 252, 94, 24
    btnCancel.Font.Name = "Segoe UI"
    btnCancel.Caption = tr("BTN_CANCEL")
End Sub

Private Sub optExisting_Click()
    UpdateModeState
    EvaluateSelectedDisk
End Sub

Private Sub optNewInstall_Click()
    UpdateModeState
    EvaluateSelectedDisk
End Sub

Private Sub UpdateModeState()
    Dim isEx As Boolean
    isEx = optExisting.value
    
    txtOllamaDir.Enabled = isEx
    btnBrowseOllama.Enabled = isEx
    txtComfyDir.Enabled = isEx
    btnBrowseComfy.Enabled = isEx
    
    txtTargetDir.Enabled = Not isEx
    btnBrowseTarget.Enabled = Not isEx
    btnDefaultTarget.Enabled = Not isEx
End Sub

Private Sub btnBrowseOllama_Click()
    Dim p As String
    p = BrowseFolder(tr("LBL_OLLAMA_PATH"), txtOllamaDir.Text)
    If p <> "" Then txtOllamaDir.Text = p
End Sub

Private Sub btnBrowseComfy_Click()
    Dim p As String
    p = BrowseFolder(tr("LBL_COMFY_PATH"), txtComfyDir.Text)
    If p <> "" Then
        txtComfyDir.Text = p
        EvaluateSelectedDisk
    End If
End Sub

Private Sub btnBrowseTarget_Click()
    Dim p As String
    p = BrowseFolder(tr("DLG_BROWSE"), txtTargetDir.Text)
    If p <> "" Then
        txtTargetDir.Text = p
        EvaluateSelectedDisk
    End If
End Sub

Private Sub btnDefaultTarget_Click()
    txtTargetDir.Text = GetBestDefaultInstallDir()
    EvaluateSelectedDisk
End Sub

Private Sub txtTargetDir_Change()
    EvaluateSelectedDisk
End Sub

Private Sub EvaluateSelectedDisk()
    Dim checkPath As String
    If optExisting.value Then
        checkPath = Trim(txtComfyDir.Text)
        If checkPath = "" Then checkPath = Trim(txtTargetDir.Text)
    Else
        checkPath = Trim(txtTargetDir.Text)
    End If
    
    If Len(checkPath) < 2 Then
        lblDiskInfo.Caption = tr("MSG_NO_DIR")
        lblDiskInfo.ForeColor = RGB(180, 0, 0)
        Exit Sub
    End If
    
    Dim driveLetter As String, freeGB As Double, isSSD As Boolean, diskTypeStr As String
    driveLetter = UCase(Left(checkPath, 1)) & ":"
    
    If Not GetDriveDetails(driveLetter, freeGB, isSSD, diskTypeStr) Then
        lblDiskInfo.Caption = tr("DISK_NOT_FOUND") & " (" & driveLetter & ")"
        lblDiskInfo.ForeColor = RGB(180, 0, 0)
        Exit Sub
    End If
    
    Dim reqGB As Double
    reqGB = IIf(optExisting.value, 5#, 35#)
    
    Dim infoMsg As String
    infoMsg = Replace(tr("DISK_STATUS_FMT"), "{0}", driveLetter)
    infoMsg = Replace(infoMsg, "{1}", diskTypeStr)
    infoMsg = Replace(infoMsg, "{2}", Format(freeGB, "0.1"))
    infoMsg = Replace(infoMsg, "{3}", Format(reqGB, "0"))
    
    If freeGB < reqGB Then
        lblDiskInfo.Caption = infoMsg & vbCrLf & tr("DISK_LOW_SPACE")
        lblDiskInfo.ForeColor = RGB(200, 0, 0)
    ElseIf Not isSSD Then
        lblDiskInfo.Caption = infoMsg & vbCrLf & tr("DISK_HDD_WARN")
        lblDiskInfo.ForeColor = RGB(190, 95, 0)
    Else
        lblDiskInfo.Caption = infoMsg & vbCrLf & tr("DISK_SSD_OK")
        lblDiskInfo.ForeColor = RGB(0, 125, 0)
    End If
End Sub

Private Sub btnContinue_Click()
    If optExisting.value Then
        Dim olDir As String, cfDir As String
        olDir = Trim(txtOllamaDir.Text)
        cfDir = Trim(txtComfyDir.Text)
        
        If olDir <> "" Then CustomOllamaDir = olDir
        If cfDir <> "" Then
            ' Если пользователь указал саму папку ComfyUI_windows_portable, берём родительскую
            If LCase(Right(cfDir, 24)) = "comfyui_windows_portable" Then
                InstComfyParentDir = CreateObject("Scripting.FileSystemObject").GetParentFolderName(cfDir)
            Else
                InstComfyParentDir = cfDir
            End If
        End If
    Else
        Dim tgt As String
        tgt = Trim(txtTargetDir.Text)
        If tgt = "" Then
            MsgBoxU tr("MSG_NO_DIR"), vbExclamation, tr("WIN_TITLE")
            Exit Sub
        End If
        
        Dim driveLetter As String, freeGB As Double, isSSD As Boolean, diskTypeStr As String
        driveLetter = UCase(Left(tgt, 1)) & ":"
        If GetDriveDetails(driveLetter, freeGB, isSSD, diskTypeStr) Then
            If freeGB < 35# Then
                If MsgBoxU(tr("DISK_LOW_SPACE_ASK"), vbYesNo + vbExclamation, tr("WIN_TITLE")) = vbNo Then Exit Sub
            ElseIf Not isSSD Then
                If MsgBoxU(tr("DISK_HDD_ASK"), vbYesNo + vbExclamation, tr("WIN_TITLE")) = vbNo Then Exit Sub
            End If
        End If
        
        InstComfyParentDir = tgt
    End If
    
    UserConfirmed = True
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    UserConfirmed = False
    Me.Hide
End Sub
