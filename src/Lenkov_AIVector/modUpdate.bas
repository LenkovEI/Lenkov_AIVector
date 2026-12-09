Attribute VB_Name = "modUpdate"
Option Explicit
Option Private Module

Public LatestReleaseTag As String
Public LatestReleaseBody As String
Public LatestReleaseUrl As String

Public Sub CheckForUpdates(Optional ByVal forceCheck As Boolean = False)
    On Error GoTo ErrHandler
    
    If Trim(CfgGitHubOwner) = "" Or Trim(CfgGitHubRepo) = "" Then Exit Sub
    
    If Not forceCheck Then
        If IsDate(CfgLastUpdateCheck) Then
            If DateDiff("d", CDate(CfgLastUpdateCheck), Date) < CfgCheckIntervalDays Then
                Exit Sub
            End If
        End If
    End If
    
    Dim apiUrl As String
    apiUrl = "https://api." & "github" & ".com/repos/" & Trim(CfgGitHubOwner) & "/" & Trim(CfgGitHubRepo) & "/releases/latest"
    
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 5000, 5000, 10000, 15000
    http.SetProxy 0
    http.Option(4) = 13056 ' Игнорировать ошибки корпоративных SSL-фильтров
    http.Option(6) = True  ' Разрешить редиректы
    
    http.Open "GET", apiUrl, False
    http.setRequestHeader "Accept", "application/vnd.github+json"
    http.setRequestHeader "User-Agent", "Lenkov-AIVector-CorelDRAW"
    http.Send
    
    If http.Status <> 200 Then
        LogAction "Update HTTP Error", "Status: " & http.Status & " | URL: " & apiUrl
        If forceCheck Then
            MsgBoxU t("UPD_ERROR") & vbCrLf & "HTTP " & http.Status & " (" & apiUrl & ")", vbExclamation, t("APP_TITLE")
        End If
        Exit Sub
    End If
    
    Dim resp As String
    resp = http.responseText
    Set http = Nothing
    
    CfgLastUpdateCheck = Format(Date, "yyyy-mm-dd")
    SaveConfiguration
    
    LatestReleaseTag = ExtractJsonStringField(resp, "tag_name")
    LatestReleaseUrl = ExtractJsonStringField(resp, "html_url")
    LatestReleaseBody = ExtractJsonStringField(resp, "body")
    
    If LatestReleaseTag = "" Then Exit Sub
    
    If CompareVersions(APP_VERSION, LatestReleaseTag) > 0 Then
        LogAction "Update", "New version available: " & LatestReleaseTag & " (current: " & APP_VERSION & ")"
        frmUpdateNotify.Show vbModeless
    Else
        LogAction "Update", "No updates found. Current: " & APP_VERSION & ", Latest: " & LatestReleaseTag
        If forceCheck Then
            MsgBoxU t("UPD_NO_UPDATES") & " (v" & APP_VERSION & ")", vbInformation, t("APP_TITLE")
        End If
    End If
    Exit Sub

ErrHandler:
    LogAction "Update Error", Err.Description
    If forceCheck Then
        MsgBoxU t("UPD_ERROR") & vbCrLf & Err.Description, vbExclamation, t("APP_TITLE")
    End If
End Sub

Public Function CompareVersions(ByVal currentVer As String, ByVal latestVer As String) As Long
    Dim cClean As String, lClean As String
    cClean = Replace(LCase(Trim(currentVer)), "v", "")
    lClean = Replace(LCase(Trim(latestVer)), "v", "")
    
    Dim cParts() As String, lParts() As String
    cParts = Split(cClean, ".")
    lParts = Split(lClean, ".")
    
    Dim maxIdx As Long
    maxIdx = IIf(UBound(cParts) > UBound(lParts), UBound(cParts), UBound(lParts))
    
    Dim i As Long, cNum As Long, lNum As Long
    For i = 0 To maxIdx
        If i <= UBound(cParts) Then cNum = val(cParts(i)) Else cNum = 0
        If i <= UBound(lParts) Then lNum = val(lParts(i)) Else lNum = 0
        
        If lNum > cNum Then
            CompareVersions = 1
            Exit Function
        ElseIf lNum < cNum Then
            CompareVersions = -1
            Exit Function
        End If
    Next i
    
    CompareVersions = 0
End Function

Private Function ExtractJsonStringField(ByVal jsonText As String, ByVal fieldName As String) As String
    Dim pattern As String
    pattern = """" & fieldName & """\s*:\s*"""
    
    Dim regEx As Object
    Set regEx = CreateObject("VBScript.RegExp")
    regEx.pattern = pattern
    regEx.IgnoreCase = True
    
    Dim matches As Object
    Set matches = regEx.Execute(jsonText)
    If matches.Count = 0 Then Exit Function
    
    Dim startPos As Long
    startPos = matches(0).FirstIndex + matches(0).Length + 1
    
    Dim i As Long, ch As String, prevCh As String, res As String
    For i = startPos To Len(jsonText)
        ch = Mid$(jsonText, i, 1)
        If ch = """" And prevCh <> "\" Then
            Exit For
        End If
        res = res & ch
        If prevCh = "\" And ch = "\" Then prevCh = "" Else prevCh = ch
    Next i
    
    res = Replace(res, "\r\n", vbCrLf)
    res = Replace(res, "\n", vbCrLf)
    res = Replace(res, "\""", """")
    res = Replace(res, "\\", "\")
    ExtractJsonStringField = Trim(res)
End Function

