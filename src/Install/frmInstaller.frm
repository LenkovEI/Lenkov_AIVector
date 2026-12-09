VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmInstaller 
   Caption         =   "Lenkov AI Vector — Установщик / Installer"
   ClientHeight    =   5610
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8160
   OleObjectBlob   =   "frmInstaller.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmInstaller"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    InitInstallerDefaults
    
    With Me.cmbLang
        .Clear
        .AddItem "Русский"
        .AddItem "English"
        .AddItem ChrW(&H7B80) & ChrW(&H4F53) & ChrW(&H4E2D) & ChrW(&H6587)
        
        Select Case UCase(InstLang)
            Case "RU": .ListIndex = 0
            Case "ZH": .ListIndex = 2
            Case Else: .ListIndex = 1
        End Select
    End With
    
    Me.txtInstallDir.Text = InstComfyParentDir
    ApplyInstallerLanguage
End Sub

Private Sub cmbLang_Click()
    Select Case Me.cmbLang.ListIndex
        Case 0: InstLang = "RU"
        Case 2: InstLang = "ZH"
        Case Else: InstLang = "EN"
    End Select
    ApplyInstallerLanguage
End Sub

Public Sub ApplyInstallerLanguage()
    Me.Caption = tr("WIN_TITLE")
    Me.lblTitle.Caption = tr("LBL_HEADER")
    Me.btnBrowse.Caption = tr("BTN_BROWSE")
    Me.btnUninstall.Caption = tr("BTN_UNINSTALL")
    Me.btnClose.Caption = tr("BTN_CLOSE")
    
    ' Убираем текст "Frame1" с прогресс-бара и даём чуть больше места предупреждению
    Me.fraProgressBg.Caption = ""
    If Me.lblTimeWarning.Height < 34 Then Me.lblTimeWarning.Height = 34
    If Me.lblProgressBar.Width <= 2 Then Me.lblStep.Caption = tr("STEP_READY")
    
    Dim gpuDesc As String
    If CheckGPU(gpuDesc) Then
        Me.lblGpuStatus.Caption = tr("GPU_OK") & Replace(gpuDesc, vbCrLf, " ")
        Me.lblGpuStatus.ForeColor = RGB(0, 130, 0)
        Me.btnInstall.Enabled = True
    Else
        Me.lblGpuStatus.Caption = tr("GPU_FAIL")
        Me.lblGpuStatus.ForeColor = RGB(200, 0, 0)
        Me.btnInstall.Enabled = False
    End If
    
    If HasInterruptedInstall() Then
        Me.btnInstall.Caption = tr("BTN_RESUME")
        Me.lblTimeWarning.Caption = tr("WARN_RESUME")
    Else
        Me.btnInstall.Caption = tr("BTN_INSTALL")
        Me.lblTimeWarning.Caption = tr("WARN_INITIAL")
    End If
End Sub


Private Sub btnBrowse_Click()
    Dim p As String
    p = BrowseFolder(tr("DLG_BROWSE"), Me.txtInstallDir.Text)
    If p <> "" Then
        Me.txtInstallDir.Text = p
        InstComfyParentDir = p
    End If
End Sub

Private Sub btnInstall_Click()
    ' Открываем окно ручного выбора путей (Ollama / ComfyUI) или выбора SSD-диска
    Load frmPathSetup
    frmPathSetup.Show vbModal
    
    If Not frmPathSetup.UserConfirmed Then
        Unload frmPathSetup
        Exit Sub
    End If
    Unload frmPathSetup
    
    Me.txtInstallDir.Text = InstComfyParentDir
    
    SetControlsEnabled False
    RunFullInstallation
    SetControlsEnabled True
    ApplyInstallerLanguage
End Sub

Private Sub btnUninstall_Click()
    InstComfyParentDir = Trim(Me.txtInstallDir.Text)
    
    Dim ans As VbMsgBoxResult
    ans = MsgBox(tr("MSG_UNINST_ASK"), vbYesNoCancel + vbQuestion, tr("BTN_UNINSTALL"))
    If ans = vbCancel Then Exit Sub
    
    SetControlsEnabled False
    RunFullUninstallation (ans = vbNo)
    SetControlsEnabled True
    ApplyInstallerLanguage
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub SetControlsEnabled(ByVal state As Boolean)
    Me.btnInstall.Enabled = state
    Me.btnUninstall.Enabled = state
    Me.btnBrowse.Enabled = state
    Me.txtInstallDir.Enabled = state
    Me.btnClose.Enabled = state
    Me.cmbLang.Enabled = state
End Sub

Public Sub UpdateProgress(ByVal pct As Integer, ByVal stepText As String, ByVal etaText As String)
    On Error Resume Next
    If pct < 0 Then pct = 0
    If pct > 100 Then pct = 100
    Me.lblProgressBar.Width = (Me.fraProgressBg.Width * pct) / 100#
    Me.lblStep.Caption = stepText & " (" & pct & "%)"
    If etaText <> "" Then
        Me.lblTimeWarning.Caption = etaText
    End If
    DoEvents
    On Error GoTo 0
End Sub

Public Sub AppendLog(ByVal msg As String)
    On Error Resume Next
    Dim lineText As String
    lineText = Format(Now, "hh:nn:ss") & " | " & msg
    Me.txtLog.Text = Me.txtLog.Text & lineText & vbCrLf
    Me.txtLog.SelStart = Len(Me.txtLog.Text)
    DoEvents
    
    Dim fNum As Integer
    fNum = FreeFile
    Open GetLogFilePath() For Append As #fNum
    Print #fNum, lineText
    Close #fNum
    On Error GoTo 0
End Sub
