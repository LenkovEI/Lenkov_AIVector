Attribute VB_Name = "modHelpScroll"
Option Explicit
Option Private Module

Private Type POINTAPI
    x As Long
    y As Long
End Type

Private Type MSG
    hwnd As LongPtr
    message As Long
    wParam As LongPtr
    lParam As LongPtr
    time As Long
    pt As POINTAPI
End Type

Private Declare PtrSafe Function SetWindowsHookExW Lib "user32" _
    (ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hMod As LongPtr, ByVal dwThreadId As Long) As LongPtr

Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" _
    (ByVal hhk As LongPtr) As Long

Private Declare PtrSafe Function CallNextHookEx Lib "user32" _
    (ByVal hhk As LongPtr, ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As LongPtr)

Private Const WH_GETMESSAGE As Long = 3
Private Const WM_MOUSEWHEEL As Long = &H20A

Private hHookWheel As LongPtr
Private targetFrame As MSForms.Frame

Public Sub HookHelpMouseWheel(ByVal frmContainer As MSForms.Frame)
    UnhookHelpMouseWheel
    Set targetFrame = frmContainer
    hHookWheel = SetWindowsHookExW(WH_GETMESSAGE, AddressOf HelpWheelProc, 0, GetCurrentThreadId())
End Sub

Public Sub UnhookHelpMouseWheel()
    If hHookWheel <> 0 Then
        UnhookWindowsHookEx hHookWheel
        hHookWheel = 0
    End If
    Set targetFrame = Nothing
End Sub

Private Function HelpWheelProc(ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    On Error Resume Next
    If nCode >= 0 And Not targetFrame Is Nothing Then
        Dim m As MSG
        CopyMemory m, ByVal lParam, LenB(m)
        If m.message = WM_MOUSEWHEEL Then
            Dim delta As Integer
            delta = CInt((CLng(m.wParam \ 65536) And &HFFFF&))
            Dim newTop As Single
            newTop = targetFrame.ScrollTop - (delta / 120#) * 36#
            If newTop < 0 Then newTop = 0
            If newTop > (targetFrame.ScrollHeight - targetFrame.InsideHeight) Then
                newTop = targetFrame.ScrollHeight - targetFrame.InsideHeight
            End If
            If newTop < 0 Then newTop = 0
            targetFrame.ScrollTop = newTop
        End If
    End If
    HelpWheelProc = CallNextHookEx(hHookWheel, nCode, wParam, lParam)
End Function

