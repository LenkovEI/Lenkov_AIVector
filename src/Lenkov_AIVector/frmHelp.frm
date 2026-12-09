VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmHelp 
   Caption         =   "UserForm1"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmHelp.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmHelp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function FindWindowA Lib "user32" _
    (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr

Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr

Private Declare PtrSafe Function SetWindowTextW Lib "user32" _
    (ByVal hwnd As LongPtr, ByVal lpString As LongPtr) As Long

Private WithEvents cmbHelpLang As MSForms.ComboBox
Attribute cmbHelpLang.VB_VarHelpID = -1
Private WithEvents btnCloseHelp As MSForms.CommandButton
Attribute btnCloseHelp.VB_VarHelpID = -1

Private lblTopTitle As MSForms.Label
Private fraScroll As MSForms.Frame
Private curY As Single
Private formHwnd As LongPtr

Private Const CONTENT_WIDTH As Single = 610
Private Const LEFT_MARGIN As Single = 14

Private Sub UserForm_Initialize()
    Me.Width = 680
    Me.Height = 520
    
    BuildTopAndBottomUI
    
    With cmbHelpLang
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
    
    RenderHelpDocument
End Sub

Private Sub UserForm_Activate()
    If formHwnd = 0 Then
        formHwnd = FindWindowA("ThunderDFrame", Me.Caption)
        If formHwnd = 0 Then formHwnd = GetActiveWindow()
    End If
    UpdateUnicodeCaption
    HookHelpMouseWheel fraScroll
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    UnhookHelpMouseWheel
End Sub

Private Sub UpdateUnicodeCaption()
    Dim winTitle As String
    winTitle = t("HELP_WIN_TITLE") & " - v" & APP_VERSION
    
    If formHwnd = 0 Then
        formHwnd = FindWindowA("ThunderDFrame", Me.Caption)
    End If
    
    Me.Caption = winTitle
    
    If formHwnd <> 0 Then
        SetWindowTextW formHwnd, StrPtr(winTitle)
    End If
End Sub

Private Sub BuildTopAndBottomUI()
    Set lblTopTitle = Me.Controls.Add("Forms.Label.1", "lblTopTitle", True)
    lblTopTitle.Move 14, 10, 495, 22
    lblTopTitle.Font.Name = "Microsoft YaHei"
    lblTopTitle.Font.Size = 12
    lblTopTitle.Font.Bold = True
    lblTopTitle.ForeColor = RGB(18, 65, 130)
    
    Set cmbHelpLang = Me.Controls.Add("Forms.ComboBox.1", "cmbHelpLang", True)
    cmbHelpLang.Move 525, 10, 132, 20
    cmbHelpLang.Style = fmStyleDropDownList
    cmbHelpLang.Font.Name = "Microsoft YaHei"
    cmbHelpLang.Font.Size = 9
    
    Set fraScroll = Me.Controls.Add("Forms.Frame.1", "fraScroll", True)
    fraScroll.Move 12, 38, 646, 412
    fraScroll.Caption = ""
    fraScroll.BackColor = RGB(255, 255, 255)
    fraScroll.BorderStyle = fmBorderStyleSingle
    fraScroll.BorderColor = RGB(210, 215, 225)
    fraScroll.ScrollBars = fmScrollBarsVertical
    fraScroll.KeepScrollBarsVisible = fmScrollBarsVertical
    
    Set btnCloseHelp = Me.Controls.Add("Forms.CommandButton.1", "btnCloseHelp", True)
    btnCloseHelp.Move 538, 458, 120, 24
    btnCloseHelp.Font.Name = "Microsoft YaHei"
    btnCloseHelp.Font.Size = 9.5
    btnCloseHelp.Font.Bold = True
End Sub

Private Sub cmbHelpLang_Click()
    Select Case cmbHelpLang.ListIndex
        Case 1: CfgLanguage = "RU"
        Case 2: CfgLanguage = "ZH"
        Case Else: CfgLanguage = "EN"
    End Select
    RenderHelpDocument
End Sub

Private Sub btnCloseHelp_Click()
    UnhookHelpMouseWheel
    Unload Me
End Sub

Public Sub RenderHelpDocument()
    UpdateUnicodeCaption
    lblTopTitle.Caption = t("HELP_DOC_HEADER")
    btnCloseHelp.Caption = t("BTN_CLOSE")
    
    Dim idx As Long
    For idx = fraScroll.Controls.Count - 1 To 0 Step -1
        fraScroll.Controls.Remove idx
    Next idx
    
    fraScroll.ScrollTop = 0
    curY = 12
    
    Dim rawDoc As String
    rawDoc = GetFullUserGuideMarkup()
    
    Dim lines() As String, i As Long, lineStr As String
    lines = Split(rawDoc, vbCrLf)
    
    For i = LBound(lines) To UBound(lines)
        lineStr = lines(i)
        If Left$(lineStr, 4) = "[H1]" Then
            AddSectionHeader Mid$(lineStr, 5)
        ElseIf Left$(lineStr, 4) = "[H2]" Then
            AddSubHeader Mid$(lineStr, 5)
        ElseIf Left$(lineStr, 6) = "[WARN]" Then
            AddWarningBox Mid$(lineStr, 7)
        ElseIf Left$(lineStr, 6) = "[CODE]" Then
            AddCodeBox Mid$(lineStr, 7)
        ElseIf Left$(lineStr, 6) = "[LIST]" Then
            AddParagraph Mid$(lineStr, 7), 16, False
        ElseIf Trim$(lineStr) = "" Then
            curY = curY + 6
        Else
            AddParagraph lineStr, 0, False
        End If
    Next i
    
    fraScroll.ScrollHeight = curY + 24
End Sub

' Безопасная настройка ширины и авто-высоты Label без сжатия в 1 столбец
Private Sub SetLabelAutoHeight(ByVal lbl As MSForms.Label, ByVal boxWidth As Single, ByVal textStr As String)
    lbl.AutoSize = False
    lbl.WordWrap = True
    lbl.Width = boxWidth
    lbl.Height = 2000
    lbl.Caption = textStr
    lbl.AutoSize = True
    If lbl.Width <> boxWidth Then
        lbl.Width = boxWidth
    End If
End Sub

Private Sub AddSectionHeader(ByVal textStr As String)
    curY = curY + 6
    Dim lbl As MSForms.Label
    Set lbl = fraScroll.Controls.Add("Forms.Label.1")
    With lbl
        .Left = LEFT_MARGIN
        .Top = curY
        .Font.Name = "Microsoft YaHei"
        .Font.Size = 11.5
        .Font.Bold = True
        .ForeColor = RGB(18, 70, 145)
        .BackStyle = fmBackStyleTransparent
    End With
    SetLabelAutoHeight lbl, CONTENT_WIDTH, textStr
    curY = curY + lbl.Height + 3
    
    Dim lineBox As MSForms.Label
    Set lineBox = fraScroll.Controls.Add("Forms.Label.1")
    With lineBox
        .Left = LEFT_MARGIN
        .Top = curY
        .Width = CONTENT_WIDTH
        .Height = 1
        .BackColor = RGB(200, 212, 230)
        .Caption = ""
    End With
    curY = curY + 7
End Sub

Private Sub AddSubHeader(ByVal textStr As String)
    curY = curY + 4
    Dim lbl As MSForms.Label
    Set lbl = fraScroll.Controls.Add("Forms.Label.1")
    With lbl
        .Left = LEFT_MARGIN
        .Top = curY
        .Font.Name = "Microsoft YaHei"
        .Font.Size = 10
        .Font.Bold = True
        .ForeColor = RGB(45, 55, 72)
        .BackStyle = fmBackStyleTransparent
    End With
    SetLabelAutoHeight lbl, CONTENT_WIDTH, textStr
    curY = curY + lbl.Height + 4
End Sub

Private Sub AddParagraph(ByVal textStr As String, ByVal extraIndent As Single, ByVal isBold As Boolean)
    Dim lbl As MSForms.Label
    Set lbl = fraScroll.Controls.Add("Forms.Label.1")
    With lbl
        .Left = LEFT_MARGIN + extraIndent
        .Top = curY
        .Font.Name = "Microsoft YaHei"
        .Font.Size = 9.25
        .Font.Bold = isBold
        .ForeColor = RGB(30, 35, 42)
        .BackStyle = fmBackStyleTransparent
    End With
    SetLabelAutoHeight lbl, CONTENT_WIDTH - extraIndent, textStr
    curY = curY + lbl.Height + 4
End Sub

Private Sub AddWarningBox(ByVal textStr As String)
    curY = curY + 4
    Dim pad As Single: pad = 8
    Dim innerW As Single: innerW = CONTENT_WIDTH - pad * 2 - 4
    
    Dim bg As MSForms.Label
    Set bg = fraScroll.Controls.Add("Forms.Label.1")
    bg.Left = LEFT_MARGIN
    bg.Top = curY
    bg.Width = CONTENT_WIDTH
    bg.BackColor = RGB(255, 248, 225)
    bg.BorderStyle = fmBorderStyleSingle
    bg.BorderColor = RGB(230, 175, 50)
    bg.Caption = ""
    
    Dim stripe As MSForms.Label
    Set stripe = fraScroll.Controls.Add("Forms.Label.1")
    stripe.Left = LEFT_MARGIN
    stripe.Top = curY
    stripe.Width = 4
    stripe.BackColor = RGB(215, 130, 15)
    stripe.Caption = ""
    
    Dim lbl As MSForms.Label
    Set lbl = fraScroll.Controls.Add("Forms.Label.1")
    With lbl
        .Left = LEFT_MARGIN + pad + 4
        .Top = curY + pad
        .Font.Name = "Microsoft YaHei"
        .Font.Size = 9.25
        .Font.Bold = True
        .ForeColor = RGB(120, 65, 5)
        .BackStyle = fmBackStyleTransparent
    End With
    SetLabelAutoHeight lbl, innerW, textStr
    
    Dim boxH As Single
    boxH = lbl.Height + pad * 2
    bg.Height = boxH
    stripe.Height = boxH
    curY = curY + boxH + 6
End Sub

Private Sub AddCodeBox(ByVal textStr As String)
    curY = curY + 2
    Dim pad As Single: pad = 6
    Dim boxW As Single: boxW = CONTENT_WIDTH - 12
    Dim innerW As Single: innerW = boxW - pad * 2
    
    Dim bg As MSForms.Label
    Set bg = fraScroll.Controls.Add("Forms.Label.1")
    bg.Left = LEFT_MARGIN + 12
    bg.Top = curY
    bg.Width = boxW
    bg.BackColor = RGB(242, 244, 248)
    bg.BorderStyle = fmBorderStyleSingle
    bg.BorderColor = RGB(210, 216, 226)
    bg.Caption = ""
    
    Dim lbl As MSForms.Label
    Set lbl = fraScroll.Controls.Add("Forms.Label.1")
    With lbl
        .Left = LEFT_MARGIN + 12 + pad
        .Top = curY + pad
        .Font.Name = "Consolas"
        .Font.Size = 9
        .ForeColor = RGB(25, 45, 80)
        .BackStyle = fmBackStyleTransparent
    End With
    SetLabelAutoHeight lbl, innerW, textStr
    
    Dim boxH As Single
    boxH = lbl.Height + pad * 2
    bg.Height = boxH
    curY = curY + boxH + 5
End Sub

