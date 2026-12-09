VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmUpdateNotify 
   Caption         =   "UserForm1"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmUpdateNotify.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmUpdateNotify"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function FindWindowA Lib "user32" _
    (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr

Private Declare PtrSafe Function SetWindowTextW Lib "user32" _
    (ByVal hwnd As LongPtr, ByVal lpString As LongPtr) As Long

Private Declare PtrSafe Function SetWindowPos Lib "user32" _
    (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, _
     ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, _
     ByVal uFlags As Long) As Long

Private Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" _
    (ByVal hwnd As LongPtr, ByVal lpOperation As String, ByVal lpFile As String, _
     ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As LongPtr

Private Const HWND_TOPMOST As LongPtr = -1
Private Const SWP_NOMOVE As Long = &H2
Private Const SWP_NOSIZE As Long = &H1

Private Sub UserForm_Initialize()
    Dim titleText As String
    titleText = t("UPD_TITLE")
    Me.Caption = titleText
    
    Dim hwnd As LongPtr
    hwnd = FindWindowA("ThunderDFrame", Me.Caption)
    If hwnd <> 0 Then
        SetWindowTextW hwnd, StrPtr(titleText)
    End If
    
    Me.lblCurrentVer.Caption = t("UPD_CURRENT") & ": v" & APP_VERSION
    Me.lblNewVer.Caption = t("UPD_NEW") & ": " & LatestReleaseTag
    Me.lblWhatsNew.Caption = t("UPD_WHATS_NEW") & ":"
    Me.txtChangelog.text = IIf(LatestReleaseBody <> "", LatestReleaseBody, "Bug fixes and performance improvements.")
    Me.btnDownload.Caption = t("UPD_DOWNLOAD")
    Me.btnLater.Caption = t("UPD_LATER")
End Sub

Private Sub UserForm_Activate()
    ' Закрепляем окно поверх всех окон (AlwaysOnTop) и повторно обновляем Unicode-заголовок
    Dim titleText As String
    titleText = t("UPD_TITLE")
    
    Dim hwnd As LongPtr
    hwnd = FindWindowA("ThunderDFrame", Me.Caption)
    If hwnd <> 0 Then
        SetWindowTextW hwnd, StrPtr(titleText)
        SetWindowPos hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE
    End If
End Sub

Private Sub btnDownload_Click()
    If Trim(LatestReleaseUrl) <> "" Then
        ShellExecute 0, "open", LatestReleaseUrl, vbNullString, vbNullString, 1
    End If
    Unload Me
End Sub

Private Sub btnLater_Click()
    Unload Me
End Sub


