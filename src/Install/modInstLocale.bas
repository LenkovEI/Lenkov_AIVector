Attribute VB_Name = "modInstLocale"
Option Explicit
Option Private Module

Public InstLang As String
Private Declare PtrSafe Function MessageBoxW Lib "user32" ( _
    ByVal hwnd As LongPtr, _
    ByVal lpText As LongPtr, _
    ByVal lpCaption As LongPtr, _
    ByVal wType As Long) As Long

Public Function MsgBoxU(ByVal prompt As String, Optional ByVal buttons As VbMsgBoxStyle = vbOKOnly, Optional ByVal title As String = "Lenkov AI Vector") As VbMsgBoxResult
    MsgBoxU = MessageBoxW(0, StrPtr(prompt), StrPtr(title), buttons)
End Function


' Вспомогательная функция декодирования строк формата \uXXXX для упрощённого китайского
Private Function U(ByVal escapedStr As String) As String
    Dim i As Long, res As String, hexCode As String
    i = 1
    Do While i <= Len(escapedStr)
        If Mid$(escapedStr, i, 2) = "\u" And i + 5 <= Len(escapedStr) Then
            hexCode = Mid$(escapedStr, i + 2, 4)
            res = res & ChrW$(CLng("&H" & hexCode))
            i = i + 6
        Else
            res = res & Mid$(escapedStr, i, 1)
            i = i + 1
        End If
    Loop
    U = res
End Function

Public Function tr(ByVal key As String) As String
    Dim l As String
    l = UCase(InstLang)
    If l <> "RU" And l <> "ZH" Then l = "EN"
    
    Select Case key
      Case "SETUP_WIN_TITLE"
          If l = "RU" Then tr = "Настройка папок и дисков — Lenkov AI Vector"
          If l = "EN" Then tr = "Folders & Drive Setup — Lenkov AI Vector"
          If l = "ZH" Then tr = "Folders & Drive Setup — Lenkov AI Vector"
            
        Case "SETUP_SUBTITLE"
            If l = "RU" Then tr = "Укажите папки уже установленных Ollama и ComfyUI либо выберите SSD-диск для новой установки:"
            If l = "EN" Then tr = "Specify folders for existing Ollama & ComfyUI or choose an SSD drive for new installation:"
            If l = "ZH" Then tr = U("\u8BF7\u6307\u5B9A\u5DF2\u5B89\u88C5\u7684 Ollama \u548C ComfyUI \u76EE\u5F55\uFF0C\u6216\u9009\u62E9\u7528\u4E8E\u5168\u65B0\u5B89\u88C5\u7684 SSD \u78C1\u76D8\uFF1A")
            
        Case "OPT_EXISTING"
            If l = "RU" Then tr = "Программы уже установлены (указать папки вручную)"
            If l = "EN" Then tr = "Programs are already installed (specify folders manually)"
            If l = "ZH" Then tr = U("\u7A0B\u5E8F\u5DF2\u5B89\u88C5\uFF08\u624B\u52A8\u6307\u5B9A\u6587\u4EF6\u5939\uFF09")
            
        Case "LBL_OLLAMA_PATH"
            If l = "RU" Then tr = "Папка Ollama:"
            If l = "EN" Then tr = "Ollama folder:"
            If l = "ZH" Then tr = U("Ollama \u76EE\u5F55\uFF1A")
            
        Case "LBL_COMFY_PATH"
            If l = "RU" Then tr = "Папка ComfyUI:"
            If l = "EN" Then tr = "ComfyUI folder:"
            If l = "ZH" Then tr = U("ComfyUI \u76EE\u5F55\uFF1A")
            
        Case "OPT_NEW_INSTALL"
            If l = "RU" Then tr = "Установить программы с нуля (выбор диска)"
            If l = "EN" Then tr = "Fresh installation (select target drive)"
            If l = "ZH" Then tr = U("\u5168\u65B0\u5B89\u88C5\u7A0B\u5E8F\uFF08\u9009\u62E9\u5B89\u88C5\u78C1\u76D8\uFF09")
            
        Case "LBL_TARGET_DRIVE"
            If l = "RU" Then tr = "Папка размещения (рекомендуется SSD, минимум 35 ГБ свободно):"
            If l = "EN" Then tr = "Target location (SSD recommended, at least 35 GB free):"
            If l = "ZH" Then tr = U("\u5B89\u88C5\u4F4D\u7F6E\uFF08\u5EFA\u8BAE\u4F7F\u7528 SSD\uFF0C\u81F3\u5C11\u9700\u8981 35 GB \u53EF\u7528\u7A7A\u95F4\uFF09\uFF1A")
            
        Case "BTN_DEFAULT"
            If l = "RU" Then tr = "По умолчанию"
            If l = "EN" Then tr = "Default"
            If l = "ZH" Then tr = U("\u9ED8\u8BA4")
            
        Case "BTN_CONTINUE"
            If l = "RU" Then tr = "Продолжить"
            If l = "EN" Then tr = "Continue"
            If l = "ZH" Then tr = U("\u7EE7\u7EED")
            
        Case "BTN_CANCEL"
            If l = "RU" Then tr = "Отмена"
            If l = "EN" Then tr = "Cancel"
            If l = "ZH" Then tr = U("\u53D6\u6D88")
            
        Case "DISK_NOT_FOUND"
            If l = "RU" Then tr = "Диск не найден или недоступен"
            If l = "EN" Then tr = "Drive not found or unavailable"
            If l = "ZH" Then tr = U("\u672A\u627E\u5230\u78C1\u76D8\u6216\u78C1\u76D8\u4E0D\u53EF\u7528")
            
        Case "DISK_STATUS_FMT"
            If l = "RU" Then tr = "Диск {0} | Тип: {1} | Свободно: {2} ГБ (требуется: {3} ГБ)"
            If l = "EN" Then tr = "Drive {0} | Type: {1} | Free: {2} GB (required: {3} GB)"
            If l = "ZH" Then tr = U("\u78C1\u76D8 {0} | \u7C7B\u578B\uFF1A{1} | \u53EF\u7528\uFF1A{2} GB\uFF08\u9700\u8981\uFF1A{3} GB\uFF09")
            
        Case "DISK_SSD_OK"
            If l = "RU" Then tr = "OK: Обнаружен быстрый SSD-накопитель и достаточно места."
            If l = "EN" Then tr = "OK: Fast SSD drive detected with sufficient free space."
            If l = "ZH" Then tr = U("\u6B63\u5E38\uFF1A\u68C0\u6D4B\u5230\u9AD8\u901F SSD \u4E14\u53EF\u7528\u7A7A\u95F4\u5145\u8DB3\u3002")
            
        Case "DISK_HDD_WARN"
            If l = "RU" Then tr = "Внимание: Выбран обычный HDD. Загрузка ИИ-моделей будет медленной (нужен SSD)."
            If l = "EN" Then tr = "Warning: Mechanical HDD detected. AI model loading will be slow (SSD recommended)."
            If l = "ZH" Then tr = U("\u8B66\u544A\uFF1A\u68C0\u6D4B\u5230\u673A\u68B0\u786C\u76D8 (HDD)\uFF0CAI \u6A21\u578B\u52A0\u8F7D\u4F1A\u5F88\u6162\uFF08\u5EFA\u8BAE\u4F7F\u7528 SSD\uFF09\u3002")
            
        Case "DISK_LOW_SPACE"
            If l = "RU" Then tr = "Ошибка: Недостаточно свободного места на диске!"
            If l = "EN" Then tr = "Error: Insufficient free disk space!"
            If l = "ZH" Then tr = U("\u9519\u8BEF\uFF1A\u78C1\u76D8\u53EF\u7528\u7A7A\u95F4\u4E0D\u8DB3\uFF01")
            
        Case "DISK_HDD_ASK"
            If l = "RU" Then tr = "Выбранный диск является обычным жёстким диском (HDD). Для быстрой работы нейросетей рекомендуется SSD. Всё равно продолжить установку на этот диск?"
            If l = "EN" Then tr = "The selected drive is a mechanical HDD. An SSD is strongly recommended for AI models. Continue anyway?"
            If l = "ZH" Then tr = U("\u6240\u9009\u78C1\u76D8\u4E3A\u673A\u68B0\u786C\u76D8 (HDD)\uFF0C\u5F3A\u70C8\u5EFA\u8BAE\u4F7F\u7528 SSD \u4EE5\u83B7\u5F97\u66F4\u5FEB\u901F\u5EA6\u3002\u662F\u5426\u4ECD\u8981\u7EE7\u7EED\uFF1F")
            
        Case "DISK_LOW_SPACE_ASK"
            If l = "RU" Then tr = "На выбранном диске меньше 35 ГБ свободного места — установка может прерваться из-за нехватки места. Всё равно продолжить?"
            If l = "EN" Then tr = "Less than 35 GB free on the selected drive. Installation may fail due to low disk space. Continue anyway?"
            If l = "ZH" Then tr = U("\u6240\u9009\u78C1\u76D8\u53EF\u7528\u7A7A\u95F4\u4E0D\u8DB3 35 GB\uFF0C\u5B89\u88C5\u53EF\u80FD\u4F1A\u56E0\u7A7A\u95F4\u4E0D\u8DB3\u800C\u4E2D\u65AD\u3002\u662F\u5426\u4ECD\u8981\u7EE7\u7EED\uFF1F")
        
        Case "WIN_TITLE"
            If l = "RU" Then tr = "Lenkov AI Vector — Установщик"
            If l = "EN" Then tr = "Lenkov AI Vector — Installer"
            If l = "ZH" Then tr = "Lenkov AI Vector — Installer"
            
        Case "BTN_BROWSE"
            If l = "RU" Then tr = "Выбор папки..."
            If l = "EN" Then tr = "Browse..."
            If l = "ZH" Then tr = U("\u6D4F\u89C8...")
            
        Case "STEP_READY"
            If l = "RU" Then tr = "Готово к установке (0%)"
            If l = "EN" Then tr = "Ready to install (0%)"
            If l = "ZH" Then tr = U("\u51C6\u5907\u5C31\u7EEA (0%)")
            
        Case "LBL_HEADER"
            If l = "RU" Then tr = "Установка и удаление компонентов Lenkov AI Vector"
            If l = "EN" Then tr = "Install or Uninstall Lenkov AI Vector Components"
            If l = "ZH" Then tr = U("\u5B89\u88C5\u6216\u5378\u8F7D Lenkov AI Vector \u7EC4\u4EF6")
            
        Case "GPU_OK"
            If l = "RU" Then tr = "Видеокарта подходит: "
            If l = "EN" Then tr = "GPU Compatible: "
            If l = "ZH" Then tr = U("\u663E\u5361\u517C\u5BB9\uFF1A")
            
        Case "GPU_FAIL"
            If l = "RU" Then tr = "GPU НЕ ПОДХОДИТ (требуется NVIDIA >= 12 ГБ VRAM)"
            If l = "EN" Then tr = "GPU INCOMPATIBLE (NVIDIA >= 12 GB VRAM required)"
            If l = "ZH" Then tr = U("\u663E\u5361\u4E0D\u517C\u5BB9\uFF08\u9700\u8981 NVIDIA >= 12 GB \u663E\u5B58\uFF09")
            
        Case "BTN_INSTALL"
            If l = "RU" Then tr = "Установить"
            If l = "EN" Then tr = "Install"
            If l = "ZH" Then tr = U("\u5F00\u59CB\u5B89\u88C5")
            
        Case "BTN_RESUME"
            If l = "RU" Then tr = "Продолжить установку"
            If l = "EN" Then tr = "Resume Installation"
            If l = "ZH" Then tr = U("\u7EE7\u7EED\u5B89\u88C5")
            
        Case "BTN_UNINSTALL"
            If l = "RU" Then tr = "Удалить компоненты"
            If l = "EN" Then tr = "Uninstall"
            If l = "ZH" Then tr = U("\u5378\u8F7D\u7EC4\u4EF6")
            
        Case "BTN_CLOSE"
            If l = "RU" Then tr = "Закрыть"
            If l = "EN" Then tr = "Close"
            If l = "ZH" Then tr = U("\u5173\u95ED")
            
        Case "WARN_INITIAL"
            If l = "RU" Then tr = "Внимание: первичная загрузка ИИ-моделей (~20 ГБ) занимает 15–40 мин. Время зависит от скорости интернета и уже скачанных файлов."
            If l = "EN" Then tr = "Note: Initial AI models download (~20 GB) takes 15–40 min. Time varies depending on network speed and existing files."
            If l = "ZH" Then tr = U("\u6CE8\u610F\uFF1A\u9996\u6B21\u4E0B\u8F7D AI \u6A21\u578B\uFF08\u7EA6 20 GB\uFF09\u9700\u8981 15\u201340 \u5206\u949F\uFF0C\u5177\u4F53\u65F6\u95F4\u53D6\u51B3\u4E8E\u7F51\u901F\u548C\u5DF2\u4E0B\u8F7D\u7684\u6587\u4EF6\u3002")
            
        Case "WARN_RESUME"
            If l = "RU" Then tr = "Обнаружена незавершённая установка! Готовые этапы будут пропущены, время установки сократится."
            If l = "EN" Then tr = "Interrupted installation detected! Completed steps will be skipped, reducing installation time."
            If l = "ZH" Then tr = U("\u68C0\u6D4B\u5230\u672A\u5B8C\u6210\u7684\u5B89\u88C5\uFF01\u5DF2\u5B8C\u6210\u7684\u6B65\u9AA4\u5C06\u88AB\u8DF3\u8FC7\uFF0C\u5B89\u88C5\u65F6\u95F4\u5C06\u7F29\u77ED\u3002")
            
        Case "DLG_BROWSE"
            If l = "RU" Then tr = "Выберите папку для установки ComfyUI и моделей (нужно ~35 ГБ):"
            If l = "EN" Then tr = "Select folder to install ComfyUI and models (~35 GB required):"
            If l = "ZH" Then tr = U("\u9009\u62E9 ComfyUI \u548C\u6A21\u578B\u7684\u5B89\u88C5\u76EE\u5F55\uFF08\u9700\u7EA6 35 GB \u7A7A\u95F4\uFF09\uFF1A")
            
        Case "MSG_NO_DIR"
            If l = "RU" Then tr = "Укажите папку для установки ComfyUI."
            If l = "EN" Then tr = "Please specify the ComfyUI installation folder."
            If l = "ZH" Then tr = U("\u8BF7\u6307\u5B9A ComfyUI \u5B89\u88C5\u76EE\u5F55\u3002")
            
        Case "MSG_GPU_ABORT"
            If l = "RU" Then tr = "Установка прервана. Требуется видеокарта NVIDIA с объёмом памяти не менее 12 ГБ."
            If l = "EN" Then tr = "Installation aborted. An NVIDIA GPU with at least 12 GB VRAM is required."
            If l = "ZH" Then tr = U("\u5B89\u88C5\u5DF2\u4E2D\u6B62\u3002\u9700\u8981\u663E\u5B58\u4E0D\u5C11\u4E8E 12 GB \u7684 NVIDIA \u663E\u5361\u3002")
            
        Case "STEP_1"
            If l = "RU" Then tr = "Шаг 1/7: Проверка видеокарты NVIDIA..."
            If l = "EN" Then tr = "Step 1/7: Checking NVIDIA GPU..."
            If l = "ZH" Then tr = U("\u6B65\u9AA4 1/7\uFF1A\u6B63\u5728\u68C0\u67E5 NVIDIA \u663E\u5361...")
            
        Case "DLG_SELECT_PKG"
            If l = "RU" Then tr = "Укажите архив Lenkov_AIVector_Package.zip (из распакованной папки):"
            If l = "EN" Then tr = "Select Lenkov_AIVector_Package.zip archive:"
            If l = "ZH" Then tr = U("\u8BF7\u9009\u62E9 Lenkov_AIVector_Package.zip \u538B\u7F29\u5305\uFF1A")

        Case "STEP_2"
            If l = "RU" Then tr = "Шаг 2/7: Установка файлов макроса из пакета..."
            If l = "EN" Then tr = "Step 2/7: Installing macro files from package..."
            If l = "ZH" Then tr = U("\u6B65\u9AA4 2/7\uFF1A\u6B63\u5728\u4ECE\u5B89\u88C5\u5305\u90E8\u7F72\u5B8F\u6587\u4EF6...")
            
        Case "STEP_3_OLLAMA"
            If l = "RU" Then tr = "Шаг 3/7: Загрузка и установка Ollama..."
            If l = "EN" Then tr = "Step 3/7: Downloading & installing Ollama..."
            If l = "ZH" Then tr = U("\u6B65\u9AA4 3/7\uFF1A\u6B63\u5728\u4E0B\u8F7D\u5E76\u5B89\u88C5 Ollama...")
            
        Case "STEP_3_MODEL"
            If l = "RU" Then tr = "Шаг 3/7: Загрузка языковой модели"
            If l = "EN" Then tr = "Step 3/7: Downloading language model"
            If l = "ZH" Then tr = U("\u6B65\u9AA4 3/7\uFF1A\u6B63\u5728\u4E0B\u8F7D\u8BED\u8A00\u6A21\u578B")
            
        Case "STEP_4_DL"
            If l = "RU" Then tr = "Шаг 4/7: Загрузка ComfyUI Portable"
            If l = "EN" Then tr = "Step 4/7: Downloading ComfyUI Portable"
            If l = "ZH" Then tr = U("\u6B65\u9AA4 4/7\uFF1A\u6B63\u5728\u4E0B\u8F7D ComfyUI Portable")
            
        Case "STEP_4_UNPACK"
            If l = "RU" Then tr = "Шаг 4/7: Распаковка ComfyUI Portable (3–5 мин)..."
            If l = "EN" Then tr = "Step 4/7: Extracting ComfyUI Portable (3–5 min)..."
            If l = "ZH" Then tr = U("\u6B65\u9AA4 4/7\uFF1A\u6B63\u5728\u89E3\u538B ComfyUI Portable\uFF08\u7EA6 3\u20135 \u5206\u949F\uFF09...")
            
        Case "STEP_5_NODE"
            If l = "RU" Then tr = "Шаг 5/7: Установка ноды ComfyUI-GGUF..."
            If l = "EN" Then tr = "Step 5/7: Installing ComfyUI-GGUF node..."
            If l = "ZH" Then tr = U("\u6B65\u9AA4 5/7\uFF1A\u6B63\u5728\u5B89\u88C5 ComfyUI-GGUF \u8282\u70B9...")
            
        Case "STEP_5_FLUX2"
            If l = "RU" Then tr = "Шаг 5/7: Загрузка модели Flux.2"
            If l = "EN" Then tr = "Step 5/7: Downloading Flux.2 model"
            If l = "ZH" Then tr = U("\u6B65\u9AA4 5/7\uFF1A\u6B63\u5728\u4E0B\u8F7D Flux.2 \u6A21\u578B")
            
        Case "STEP_5_FLUX1"
            If l = "RU" Then tr = "Шаг 5/7: Загрузка модели Flux.1 Schnell"
            If l = "EN" Then tr = "Step 5/7: Downloading Flux.1 Schnell model"
            If l = "ZH" Then tr = U("\u6B65\u9AA4 5/7\uFF1A\u6B63\u5728\u4E0B\u8F7D Flux.1 Schnell \u6A21\u578B")
            
        Case "STEP_5_LORA"
            If l = "RU" Then tr = "Шаг 5/7: Загрузка LoRA Lineart"
            If l = "EN" Then tr = "Step 5/7: Downloading LoRA Lineart"
            If l = "ZH" Then tr = U("\u6B65\u9AA4 5/7\uFF1A\u6B63\u5728\u4E0B\u8F7D LoRA Lineart")
            
        Case "STEP_6"
            If l = "RU" Then tr = "Шаг 6/7: Сохранение конфигурации..."
            If l = "EN" Then tr = "Step 6/7: Saving configuration..."
            If l = "ZH" Then tr = U("\u6B65\u9AA4 6/7\uFF1A\u6B63\u5728\u4FDD\u5B58\u914D\u7F6E...")
            
        Case "STEP_7"
            If l = "RU" Then tr = "Шаг 7/7: Добавление кнопки в CorelDRAW..."
            If l = "EN" Then tr = "Step 7/7: Adding button to CorelDRAW..."
            If l = "ZH" Then tr = U("\u6B65\u9AA4 7/7\uFF1A\u6B63\u5728\u5411 CorelDRAW \u6DFB\u52A0\u6309\u94AE...")
            
        Case "STEP_DONE"
            If l = "RU" Then tr = "Установка полностью завершена!"
            If l = "EN" Then tr = "Installation completed successfully!"
            If l = "ZH" Then tr = U("\u5B89\u88C5\u5DF2\u5168\u90E8\u5B8C\u6210\uFF01")
            
        Case "ETA_FMT"
            If l = "RU" Then tr = "Загружено: {0} / {1} МБ | Скорость: {2} МБ/с | Осталось: ~{3}"
            If l = "EN" Then tr = "Downloaded: {0} / {1} MB | Speed: {2} MB/s | ETA: ~{3}"
            If l = "ZH" Then tr = U("\u5DF2\u4E0B\u8F7D\uFF1A{0} / {1} MB | \u901F\u5EA6\uFF1A{2} MB/s | \u5269\u4F59\uFF1A~{3}")
            
        Case "MANUAL_TITLE"
            If l = "RU" Then tr = "Требуется ручная загрузка файла"
            If l = "EN" Then tr = "Manual File Download Required"
            If l = "ZH" Then tr = U("\u9700\u8981\u624B\u52A8\u4E0B\u8F7D\u6587\u4EF6")
            
        Case "MANUAL_BODY"
            If l = "RU" Then tr = "Не удалось автоматически скачать: {0}" & vbCrLf & vbCrLf & _
                                 "Пожалуйста, скачайте файл самостоятельно по ссылке (уже скопирована в буфер обмена), положите его в указанную папку и повторно запустите установку:" & vbCrLf & vbCrLf & _
                                 "1. Ссылка: {1}" & vbCrLf & "2. Папка: {2}" & vbCrLf & vbCrLf & "Открыть целевую папку в Проводнике сейчас?"
                                 If l = "EN" Then tr = "Failed to automatically download: {0}" & vbCrLf & vbCrLf & _
"Please download the file manually using the link below (already copied to clipboard), place it into the target folder, and run the installer again:" & vbCrLf & vbCrLf & _
"1. Link: {1}" & vbCrLf & "2. Folder: {2}" & vbCrLf & vbCrLf & "Open target folder in Explorer now?"
If l = "ZH" Then tr = U("\u65E0\u6CD5\u81EA\u52A8\u4E0B\u8F7D\uFF1A{0}") & vbCrLf & vbCrLf & _
U("\u8BF7\u4F7F\u7528\u4EE5\u4E0B\u94FE\u63A5\uFF08\u5DF2\u590D\u5236\u5230\u526A\u8D34\u677F\uFF09\u624B\u52A8\u4E0B\u8F7D\u6587\u4EF6\uFF0C\u5C06\u5176\u653E\u5165\u76EE\u6807\u6587\u4EF6\u5939\uFF0C\u7136\u540E\u91CD\u65B0\u8FD0\u884C\u5B89\u88C5\u7A0B\u5E8F\uFF1A") & vbCrLf & vbCrLf & _
U("1. \u94FE\u63A5\uFF1A{1}") & vbCrLf & U("2. \u6587\u4EF6\u5939\uFF1A{2}") & vbCrLf & vbCrLf & U("\u662F\u5426\u7ACB\u5373\u5728\u8D44\u6E90\u7BA1\u7406\u5668\u4E2D\u6253\u5F00\u76EE\u6807\u6587\u4EF6\u5939\uFF1F")
Case "MSG_DONE"
If l = "RU" Then tr = "Установка Lenkov AI Vector завершена! Кнопка запуска добавлена на стандартную панель инструментов CorelDRAW."
If l = "EN" Then tr = "Lenkov AI Vector installation complete! The launch button has been added to the CorelDRAW Standard toolbar."
If l = "ZH" Then tr = U("Lenkov AI Vector \u5B89\u88C5\u5B8C\u6210\uFF01\u542F\u52A8\u6309\u94AE\u5DF2\u6DFB\u52A0\u5230 CorelDRAW \u6807\u51C6\u5DE5\u5177\u680F\u3002")
Case "MSG_UNINST_ASK"
If l = "RU" Then tr = "Удалить макрос Lenkov_AIVector, кнопку из CorelDRAW и настройки?" & vbCrLf & vbCrLf & _
"ДА — удалить только макрос и настройки (оставить ComfyUI и Ollama)." & vbCrLf & _
"НЕТ — ПОЛНОЕ УДАЛЕНИЕ (макрос + ComfyUI + модели + Ollama)." & vbCrLf & _
"ОТМЕНА — прервать."
If l = "EN" Then tr = "Uninstall Lenkov_AIVector macro, CorelDRAW toolbar button, and settings?" & vbCrLf & vbCrLf & _
"YES — remove macro and settings only (keep ComfyUI & Ollama)." & vbCrLf & _
"NO — FULL UNINSTALL (macro + ComfyUI + models + Ollama)." & vbCrLf & _
"CANCEL — abort."
If l = "ZH" Then tr = U("\u662F\u5426\u5378\u8F7D Lenkov_AIVector \u5B8F\u3001CorelDRAW \u5DE5\u5177\u680F\u6309\u94AE\u548C\u8BBE\u7F6E\uFF1F") & vbCrLf & vbCrLf & _
U("\u662F (Yes) \u2014 \u4EC5\u5220\u9664\u5B8F\u548C\u8BBE\u7F6E\uFF08\u4FDD\u7559 ComfyUI \u548C Ollama\uFF09\u3002") & vbCrLf & _
U("\u5426 (No) \u2014 \u5B8C\u5168\u5378\u8F7D\uFF08\u5B8F + ComfyUI + \u6A21\u578B + Ollama\uFF09\u3002") & vbCrLf & _
U("\u53D6\u6D88 (Cancel) \u2014 \u4E2D\u6B62\u3002")
Case "MSG_UNINST_DONE"
If l = "RU" Then tr = "Удаление компонентов успешно завершено."
If l = "EN" Then tr = "Component uninstallation completed successfully."
If l = "ZH" Then tr = U("\u7EC4\u4EF6\u5378\u8F7D\u5DF2\u6210\u529F\u5B8C\u6210\u3002")
Case Else
tr = key
End Select
End Function

