Attribute VB_Name = "modLocale"
Option Explicit
Option Private Module

Private Declare PtrSafe Function MessageBoxW Lib "user32" _
    (ByVal hwnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal wType As Long) As Long

Public Function MsgBoxU(ByVal prompt As String, Optional ByVal buttons As VbMsgBoxStyle = vbOKOnly, Optional ByVal title As String = "") As VbMsgBoxResult
    If title = "" Then title = t("APP_TITLE")
    MsgBoxU = MessageBoxW(0, StrPtr(prompt), StrPtr(title), CLng(buttons))
End Function

' Декодирует строку из шестнадцатеричных кодов UTF-16 (4 символа на каждый символ)
Private Function U(ByVal hexCodes As String) As String
    Dim i As Long, res As String
    For i = 1 To Len(hexCodes) Step 4
        res = res & ChrW$(CLng("&H" & Mid$(hexCodes, i, 4)))
    Next i
    U = res
End Function

Public Function t(ByVal key As String) As String
    Dim lang As String
    lang = UCase(Trim(CfgLanguage))
    If lang <> "RU" And lang <> "ZH" Then lang = "EN"
    
    Select Case key
        ' === Заголовок и вкладки ===
        Case "APP_TITLE"
            Select Case lang
                Case "RU": t = "Lenkov AI Vector — Генератор вектора для CorelDRAW"
                Case "ZH": t = "Lenkov AI Vector - CorelDRAW " & U("77E291CF56FE751F62105668")
                Case Else: t = "Lenkov AI Vector — AI Vector Generator for CorelDRAW"
            End Select
        Case "TAB_GEN"
            Select Case lang
                Case "RU": t = "Генерация"
                Case "ZH": t = U("751F6210")
                Case Else: t = "Generate"
            End Select
        Case "TAB_SET"
            Select Case lang
                Case "RU": t = "Настройки"
                Case "ZH": t = U("8BBE7F6E")
                Case Else: t = "Settings"
            End Select
        Case "BTN_HELP"
            Select Case lang
                Case "RU": t = "? Справка"
                Case "ZH": t = "? " & U("5E2E52A9")
                Case Else: t = "? Help"
            End Select
        Case "BTN_CLOSE"
            Select Case lang
                Case "RU": t = "Закрыть"
                Case "ZH": t = U("517395ED")
                Case Else: t = "Close"
            End Select
        Case "HELP_WIN_TITLE"
            Select Case lang
                Case "RU": t = "Руководство пользователя — Lenkov AI Vector"
                Case "ZH": t = U("7528623763075357") & " - Lenkov AI Vector"
                Case Else: t = "User Guide — Lenkov AI Vector"
            End Select
        Case "HELP_DOC_HEADER"
            Select Case lang
                Case "RU": t = "Руководство пользователя: Lenkov AI Vector (v" & APP_VERSION & ")"
                Case "ZH": t = "Lenkov AI Vector " & U("7528623763075357") & " (v" & APP_VERSION & ")"
                Case Else: t = "User Guide: Lenkov AI Vector (v" & APP_VERSION & ")"
            End Select

        ' === Донат и поддержка ===
        Case "DONATE_TITLE"
            Select Case lang
                Case "RU": t = "Поддержать проект"
                Case "ZH": t = U("652F6301672C987976EE")
                Case Else: t = "Support the Project"
            End Select
        Case "DONATE_OPEN"
            Select Case lang
                Case "RU": t = "Открыть ссылку"
                Case "ZH": t = U("62535F0094FE63A5")
                Case Else: t = "Open Link"
            End Select
        Case "DONATE_COPY"
            Select Case lang
                Case "RU": t = "Скопировать ссылку"
                Case "ZH": t = U("590D523694FE63A5")
                Case Else: t = "Copy Link"
            End Select
        Case "DONATE_COPIED"
            Select Case lang
                Case "RU": t = "Ссылка скопирована в буфер обмена:"
                Case "ZH": t = U("94FE63A55DF2590D52365230526A8D34677FFF1A")
                Case Else: t = "Link copied to clipboard:"
            End Select
        Case "DONATE_QR_HINT", "DONATE_OFFLINE"
            Select Case lang
                Case "RU": t = "Макрос сэкономил вам 15 минут рутины? Угостите автора чашкой кофе — это мотивирует выпускать новые обновления и бесплатно делиться ими с комьюнити."
                Case "ZH": t = U("5B8F4E3A60A8828277014E86") & "15" & U("5206949F76847E4174105DE54F5C5417FF1F8BF74F5C8005559D676F549655615427201420148FD95C066FC052B162114EEC53D15E0366F4591A66F465B05E76514D8D3952064EAB7ED9793E533A3002")
                Case Else: t = "Did this macro save you 15 minutes of routine? Buy the author a cup of coffee — it motivates releasing new updates and sharing them with the community for free."
            End Select

        ' === Авто-обновление с GitHub ===
        Case "UPD_TITLE"
            Select Case lang
                Case "RU": t = "Доступно обновление Lenkov AI Vector"
                Case "ZH": t = "Lenkov AI Vector " & U("670953EF752866F465B0")
                Case Else: t = "Lenkov AI Vector Update Available"
            End Select
        Case "UPD_CURRENT"
            Select Case lang
                Case "RU": t = "Текущая версия"
                Case "ZH": t = U("5F53524D7248672C")
                Case Else: t = "Current version"
            End Select
        Case "UPD_NEW"
            Select Case lang
                Case "RU": t = "Новая версия"
                Case "ZH": t = U("670065B07248672C")
                Case Else: t = "New version"
            End Select
        Case "UPD_WHATS_NEW"
            Select Case lang
                Case "RU": t = "Что нового"
                Case "ZH": t = U("66F465B051855BB9")
                Case Else: t = "What's new"
            End Select
        Case "UPD_DOWNLOAD"
            Select Case lang
                Case "RU": t = "Скачать"
                Case "ZH": t = U("4E0B8F7D")
                Case Else: t = "Download"
            End Select
        Case "UPD_LATER"
            Select Case lang
                Case "RU": t = "Позже"
                Case "ZH": t = U("7A0D540E")
                Case Else: t = "Later"
            End Select
        Case "UPD_CHECK_NOW"
            Select Case lang
                Case "RU": t = "Проверить обновления"
                Case "ZH": t = U("68C067E566F465B0")
                Case Else: t = "Check for Updates"
            End Select
        Case "UPD_NO_UPDATES"
            Select Case lang
                Case "RU": t = "У вас установлена последняя версия!"
                Case "ZH": t = U("60A85DF25B8988C5670065B07248672CFF01")
                Case Else: t = "You have the latest version!"
            End Select
        Case "UPD_ERROR"
            Select Case lang
                Case "RU": t = "Не удалось проверить обновления с GitHub."
                Case "ZH": t = U("65E06CD54ECE") & " GitHub " & U("68C067E566F465B03002")
                Case Else: t = "Failed to check for updates on GitHub."
            End Select

        ' === Строка состояния / Прогресс ===
        Case "ST_STYLE"
            Select Case lang
                Case "RU": t = "Анализ стиля и заполняемости выделения..."
                Case "ZH": t = U("6B63572852066790624090095BF98C61768468375F0F4E0E914D8272") & "..."
                Case Else: t = "Analyzing selected object style & palette..."
            End Select
        Case "ST_OLLAMA"
            Select Case lang
                Case "RU": t = "Ollama: перевод и подготовка промта..."
                Case "ZH": t = "Ollama" & U("FF1A6B6357287FFB8BD15E764F18531663D0793A8BCD") & "..."
                Case Else: t = "Ollama: translating & optimizing prompt..."
            End Select
        Case "ST_COMFY_START"
            Select Case lang
                Case "RU": t = "Запуск сервера ComfyUI (можете продолжать работу)..."
                Case "ZH": t = U("6B635728542F52A8") & " ComfyUI " & U("670D52A15668FF0860A853EF4EE57EE77EED5DE54F5CFF09") & "..."
                Case Else: t = "Starting ComfyUI server (you can keep working)..."
            End Select
        Case "ST_COMFY_WAIT"
            Select Case lang
                Case "RU": t = "Ожидание запуска ComfyUI: "
                Case "ZH": t = U("7B495F85") & " ComfyUI " & U("542F52A8FF1A")
                Case Else: t = "Waiting for ComfyUI startup: "
            End Select
        Case "ST_GEN_VAR"
            Select Case lang
                Case "RU": t = "Генерация варианта "
                Case "ZH": t = U("6B635728751F621053D84F53") & " "
                Case Else: t = "Generating variant "
            End Select
        Case "ST_GEN_SEC"
            Select Case lang
                Case "RU": t = "Генерация вектора: "
                Case "ZH": t = U("6B635728751F621077E291CF56FEFF1A")
                Case Else: t = "Generating vector: "
            End Select
        Case "ST_SEC"
            Select Case lang
                Case "RU": t = " сек..."
                Case "ZH": t = " " & U("79D2") & "..."
                Case Else: t = " sec..."
            End Select
        Case "ST_IMPORT"
            Select Case lang
                Case "RU": t = "Импорт готового SVG в CorelDRAW..."
                Case "ZH": t = U("6B6357285C06") & " SVG " & U("5BFC5165") & " CorelDRAW..."
                Case Else: t = "Importing SVG into CorelDRAW..."
            End Select
        Case "ST_PALETTE"
            Select Case lang
                Case "RU": t = "Привязка цветов к стилю выделения..."
                Case "ZH": t = U("6B6357285C06989C82725339914D523053C280038C038272677F") & "..."
                Case Else: t = "Matching colors to reference palette..."
            End Select
        Case "ST_CMYK"
            Select Case lang
                Case "RU": t = "Конвертация палитры в CMYK..."
                Case "ZH": t = U("6B6357285C068C038272677F8F6C63624E3A") & " CMYK..."
                Case Else: t = "Converting palette to CMYK..."
            End Select
        Case "ST_DONE"
            Select Case lang
                Case "RU": t = "Готово. Сгенерировано объектов: "
                Case "ZH": t = U("5B8C621030025DF2751F62105BF98C61657091CFFF1A")
Case Else: t = "Done. Generated objects: "
End Select
Case "ST_GEN_FAIL"
Select Case lang
Case "RU": t = "Не удалось сгенерировать вектор. Подробности в логе: "
Case "ZH": t = U("751F621077E291CF56FE59318D2530028BE660C58BF767E5770B65E55FD7FF1A")
Case Else: t = "Failed to generate vector. See log: "
End Select
Case "ST_COMFY_TIMEOUT"
Select Case lang
Case "RU": t = "Таймаут запуска ComfyUI (90 сек). Проверьте лог: "
Case "ZH": t = "ComfyUI " & U("542F52A88D8565F6FF08") & "90" & U("79D2FF0930028BF768C067E565E55FD7FF1A")
Case Else: t = "ComfyUI startup timeout (90s). Check log: "
End Select
' === Вкладка 1: Генерация ===
Case "LBL_PRESET"
Select Case lang
Case "RU": t = "Пресет стиля:"
Case "ZH": t = U("98CE683C98848BBEFF1A")
Case Else: t = "Style Preset:"
End Select
Case "LBL_PROMPT"
Select Case lang
Case "RU": t = "Описание объекта (можно на любом языке):"
Case "ZH": t = U("5BF98C6163CF8FF0FF08652F63014EFB610F8BED8A00FF09FF1A")
Case Else: t = "Prompt / Description (any language):"
End Select
Case "LBL_MODEL"
Select Case lang
Case "RU": t = "Модель ComfyUI:"
Case "ZH": t = "ComfyUI " & U("6A21578BFF1A")
Case Else: t = "ComfyUI Model:"
End Select
Case "BTN_REFRESH"
Select Case lang
Case "RU": t = "Обновить"
Case "ZH": t = U("523765B0")
Case Else: t = "Refresh"
End Select
Case "LBL_LORA"
Select Case lang
Case "RU": t = "LoRA стиль:"
Case "ZH": t = "LoRA " & U("98CE683CFF1A")
Case Else: t = "LoRA Style:"
End Select
Case "LORA_NONE"
Select Case lang
Case "RU": t = "Без LoRA (Базовая модель)"
Case "ZH": t = U("65E0") & " LoRA" & U("FF0857FA78406A21578BFF09")
Case Else: t = "No LoRA (Base Model)"
End Select
Case "LBL_LORA_STR"
Select Case lang
Case "RU": t = "Сила LoRA:"
Case "ZH": t = "LoRA " & U("5F3A5EA6FF1A")
Case Else: t = "Strength:"
End Select
Case "LBL_COLORS"
Select Case lang
Case "RU": t = "Режим / Палитра цветов:"
Case "ZH": t = U("77E291CF6A215F0F") & " / " & U("989C8272657091CFFF1A")
Case Else: t = "Vector Mode / Colors:"
End Select
Case "LBL_COLOR_MODE"
Select Case lang
Case "RU": t = "Цветовая модель:"
Case "ZH": t = U("82725F697A7A95F4FF1A")
Case Else: t = "Color Space:"
End Select
Case "LBL_VARIANTS"
Select Case lang
Case "RU": t = "Вариантов:"
Case "ZH": t = U("751F6210657091CFFF1A")
Case Else: t = "Variants:"
End Select
Case "CHK_SELECTION"
Select Case lang
Case "RU": t = "Учитывать стиль и размер выделения"
Case "ZH": t = U("5339914D624090095BF98C61768498CE683C4E0E5C3A5BF8")
Case Else: t = "Match selected object style & size"
End Select
Case "BTN_GENERATE"
Select Case lang
Case "RU": t = "Сгенерировать"
Case "ZH": t = U("751F621077E291CF56FE")
Case Else: t = "Generate Vector"
End Select
' === Пресеты и тексты пресетов ===
Case "PR_0": t = IIf(lang = "RU", "Детальная иллюстрация", IIf(lang = "ZH", U("7CBE7EC677E291CF63D2753B"), "Detailed Illustration"))
Case "PR_1": t = IIf(lang = "RU", "Плоская векторная иконка", IIf(lang = "ZH", U("62415E7377E291CF56FE6807"), "Flat Vector Icon"))
Case "PR_2": t = IIf(lang = "RU", "Геометрический логотип", IIf(lang = "ZH", U("51E04F5577E291CF68075FD7"), "Geometric Logo"))
Case "PR_3": t = IIf(lang = "RU", "Бесшовный орнамент", IIf(lang = "ZH", U("65E07F1D51E04F5556FE6848"), "Seamless Pattern"))
Case "PR_4": t = IIf(lang = "RU", "Чертёж / Гравировка (одной линией)", IIf(lang = "ZH", "CAD / " & U("6FC0514996D5523BFF0853557EBF6761FF09"), "CAD / Laser Engraving (Single Line)"))
Case "PR_TXT_0": t = IIf(lang = "RU", "Детальная цветная векторная иллюстрация: ", IIf(lang = "ZH", U("7CBE7EC65F69827277E291CF63D2753BFF1A"), "Detailed colorful vector illustration: "))
Case "PR_TXT_1": t = IIf(lang = "RU", "Минималистичная плоская векторная иконка: ", IIf(lang = "ZH", U("67817B8062415E7377E291CF56FE6807FF1A"), "Minimalist flat vector icon: "))
Case "PR_TXT_2": t = IIf(lang = "RU", "Современный геометрический векторный логотип: ", IIf(lang = "ZH", U("73B04EE351E04F5577E291CF68075FD7FF1A"), "Modern geometric vector logo symbol: "))
Case "PR_TXT_3": t = IIf(lang = "RU", "Бесшовный цветной геометрический орнамент: ", IIf(lang = "ZH", U("65E07F1D5F69827251E04F5556FE6848FF1A"), "Seamless colorful geometric pattern: "))
Case "PR_TXT_4": t = IIf(lang = "RU", "Однолинейный векторный чертёж для гравировки: ", IIf(lang = "ZH", U("75284E8E6FC0514996D5523B768453557EBF77E291CF5DE57A0B56FEFF1A"), "Single-line technical vector drawing for engraving: "))
' === Режимы / цвета ===
Case "CL_0": t = IIf(lang = "RU", "2 цвета — Трафарет / Силуэт (Ч/Б)", IIf(lang = "ZH", "2" & U("827220149ED1767D526A5F712F95427A7A6A21677F"), "2 Colors — Stencil / Silhouette (B&W)"))
Case "CL_1": t = IIf(lang = "RU", "4 цвета — Минималистичная иконка", IIf(lang = "ZH", "4" & U("8272201467817B8056FE6807"), "4 Colors — Minimalist Icon"))
Case "CL_2": t = IIf(lang = "RU", "8 цветов — Стикер / Плоский логотип", IIf(lang = "ZH", "8" & U("827220148D347EB82F62415E7368075FD7"), "8 Colors — Sticker / Flat Logo"))
Case "CL_3": t = IIf(lang = "RU", "16 цветов — Оптимально (Рекомендуется)", IIf(lang = "ZH", "16" & U("8272201457478861FF0863A88350FF09"), "16 Colors — Balanced (Recommended)"))
Case "CL_4": t = IIf(lang = "RU", "32 цвета — Детальный вектор", IIf(lang = "ZH", "32" & U("827220147CBE7EC677E291CF"), "32 Colors — Detailed Artwork"))
Case "CL_5": t = IIf(lang = "RU", "64 цвета — Максимальная точность", IIf(lang = "ZH", "64" & U("8272201467009AD84FDD771F5EA6"), "64 Colors — Maximum Fidelity"))
Case "CL_6": t = IIf(lang = "RU", "Центральная линия (Лазер / Гравировка)", IIf(lang = "ZH", U("4E2D5FC37EBF8FFD8E2AFF086FC051492F96D5523BFF09"), "Centerline Trace (Laser / Engraving)"))
' === Подсказки ===
Case "HINT_CENTER": t = IIf(lang = "RU", "Совет: одиночная осевая линия без заливки (0.5 мм). Лучше для чертежей и гравировки.", IIf(lang = "ZH", U("63D0793AFF1A65E0586B5145535567614E2D5FC37EBF8DEF5F84FF08") & "0.5" & U("6BEB7C73FF09FF0C670090025408") & "CAD" & U("56FE7EB8548C6FC0514996D5523B3002"), "Tip: Single centerline path with no fill (0.5 mm). Best for CAD & laser engraving."))
Case "HINT_2COL": t = IIf(lang = "RU", "Совет: строгий Ч/Б трафарет. Используйте светлый фон, избегайте тёмных ночных сцен.", IIf(lang = "ZH", U("63D0793AFF1A7EAF9ED1767D526A5F716A215F0F30025EFA8BAE4F7F75287EAF767D80CC666FFF0C907F514D66978272591C666F3002"), "Tip: Strict B&W stencil. Best for single objects on white background, avoid dark scenes."))
Case "HINT_LOWCOL": t = IIf(lang = "RU", "Совет: 4–8 цветов отлично подходят для простых логотипов, иконок и контрастных плакатов.", IIf(lang = "ZH", U("63D0793AFF1A") & "4-8" & U("8272975E5E38900254087B806D0168075FD7300156FE6807548C9AD85BF96BD45EA66D7762A53002"), "Tip: 4–8 colors work best for simple logos, icons, and high-contrast posters."))
Case "HINT_HIGHCOL": t = IIf(lang = "RU", "Совет: 16–64 цвета передают сложные многоплановые сцены, тени и градиенты.", IIf(lang = "ZH", U("63D0793AFF1A") & "16-64" & U("827253EF4FDD7559590D6742573A666F300151495F71548C7EC6817B6E1053D83002"), "Tip: 16–64 colors preserve complex scenes, lighting, and detailed shading."))
' === Цветовые пространства ===
Case "CM_0": t = IIf(lang = "RU", "CMYK (Для печати)", IIf(lang = "ZH", "CMYK" & U("FF08537052374E137528FF09"), "CMYK (Print Ready)"))
Case "CM_1": t = IIf(lang = "RU", "RGB (Для экрана / Лазера)", IIf(lang = "ZH", "RGB" & U("FF085C4F5E552F6FC05149FF09"), "RGB (Screen / Laser)"))
' === Вкладка 2: Настройки ===
Case "LBL_LANG": t = IIf(lang = "RU", "Язык интерфейса (Language):", IIf(lang = "ZH", U("754C97628BED8A00") & " (Language)" & U("FF1A"), "Interface Language:"))
Case "LBL_OLLAMA_MODEL": t = IIf(lang = "RU", "Модель-переводчик Ollama:", IIf(lang = "ZH", "Ollama " & U("7FFB8BD16A21578BFF1A"), "Ollama Translator Model:"))
Case "CHK_REMOVE_BG": t = IIf(lang = "RU", "Удалять белый фоновый прямоугольник", IIf(lang = "ZH", U("81EA52A852209664767D827280CC666F77E95F62"), "Remove white background rectangle"))
Case "LBL_SPECKLE": t = IIf(lang = "RU", "Фильтр мелкого мусора (0-128):", IIf(lang = "ZH", U("674270B98FC76EE49608503C") & " (0-128)" & U("FF1A"), "Despeckle Filter (0-128):"))
Case "LBL_CORNER": t = IIf(lang = "RU", "Сглаживание углов (0-180, по умолч. 60):", IIf(lang = "ZH", U("62D089D25E736ED15EA6") & " (0-180" & U("FF0C9ED88BA4") & " 60)" & U("FF1A"), "Corner Threshold (0-180, default 60):"))
Case "LBL_ERR_THRESH": t = IIf(lang = "RU", "Сглаживание осевых линий (0.5-5.0):", IIf(lang = "ZH", U("4E2D5FC37EBF5E736ED15EA6") & " (0.5-5.0)" & U("FF1A"), "Centerline Smoothing (0.5-5.0):"))
Case "LBL_LINE_WIDTH": t = IIf(lang = "RU", "Толщина осевой линии (мм):", IIf(lang = "ZH", U("4E2D5FC37EBF8F6E5ED35BBD5EA6FF086BEB7C73FF09FF1A"), "Centerline Width (mm):"))
Case "BTN_SAVE": t = IIf(lang = "RU", "Сохранить настройки", IIf(lang = "ZH", U("4FDD5B588BBE7F6E"), "Save Settings"))
Case "BTN_OPEN_OUT": t = IIf(lang = "RU", "Открыть папку SVG", IIf(lang = "ZH", U("62535F00") & " SVG " & U("65874EF65939"), "Open SVG Folder"))
Case "BTN_CLEAR": t = IIf(lang = "RU", "Очистить буфер и логи", IIf(lang = "ZH", U("6E0574067F135B58548C65E55FD7"), "Clear Buffer & Logs"))
Case "BTN_STOP": t = IIf(lang = "RU", "Остановить серверы AI", IIf(lang = "ZH", U("505C6B62") & " AI " & U("670D52A1"), "Stop AI Servers"))
' === Статусы и сообщения ===
Case "ST_READY": t = IIf(lang = "RU", "Готов к работе.", IIf(lang = "ZH", U("51C659075C317EEA3002"), "Ready."))
Case "ST_NO_MODELS": t = IIf(lang = "RU", "Модели не найдены в diffusion_models", IIf(lang = "ZH", U("5728") & " diffusion_models " & U("4E2D672A627E52306A21578B"), "No models found in diffusion_models"))
Case "ST_SAVED": t = IIf(lang = "RU", "Настройки сохранены в config.ini!", IIf(lang = "ZH", U("8BBE7F6E5DF24FDD5B585230") & " config.ini" & U("FF01"), "Settings saved to config.ini!"))
Case "MSG_NO_DOC": t = IIf(lang = "RU", "Сначала откройте документ в CorelDRAW.", IIf(lang = "ZH", U("8BF751485728") & " CorelDRAW " & U("4E2D62535F004E004E2A658768633002"), "Please open a CorelDRAW document first."))
Case "MSG_NO_PROMPT": t = IIf(lang = "RU", "Введите описание объекта для генерации.", IIf(lang = "ZH", U("8BF78F9351658981751F621076845BF98C6163CF8FF03002"), "Please enter a prompt description."))
Case "MSG_CONFIRM_CLEAR": t = IIf(lang = "RU", "Удалить все сохранённые SVG из папки output, референсы и очистить логи?", IIf(lang = "ZH", U("786E5B9A898152209664") & " output " & U("65874EF659394E2D768462406709") & " SVG" & U("300153C2800356FE5E766E057A7A65E55FD75417FF1F"), "Delete all generated SVGs in output folder, references, and logs?"))
Case "MSG_STOPPED": t = IIf(lang = "RU", "Серверы Ollama и ComfyUI остановлены, видеопамять освобождена.", IIf(lang = "ZH", "Ollama " & U("548C") & " ComfyUI " & U("670D52A15DF2505C6B62FF0C663E5B585DF291CA653E3002"), "Ollama and ComfyUI servers stopped, VRAM released."))
Case Else
t = key
End Select
End Function
Public Function GetFullUserGuideMarkup() As String
Dim lang As String, s As String
lang = UCase(Trim(CfgLanguage))
If lang <> "RU" And lang <> "ZH" Then lang = "EN"
If lang = "RU" Then
s = "[H1]1. Паспорт макроса" & vbCrLf
s = s & "[LIST]• Название и версия: Lenkov AI Vector, версия " & APP_VERSION & "." & vbCrLf
s = s & "[LIST]• Назначение: локальная генерация и автоматическая трассировка векторных иллюстраций, иконок, логотипов, орнаментов и однолинейных чертежей для лазерной резки и гравировки внутри CorelDRAW 2026 по текстовому описанию или выделенному образцу." & vbCrLf
s = s & "[LIST]• Поддерживаемое ПО: Windows 10 / 11 (x64), CorelDRAW 2026 с поддержкой VBA." & vbCrLf
s = s & "[LIST]• Оборудование и серверы: дискретная видеокарта NVIDIA (>= 11,5 ГБ VRAM), локальные серверы Ollama (qwen2.5-coder:7b) и ComfyUI Portable (flux-2-klein-9b / flux1-schnell)." & vbCrLf
s = s & "[H2]Ограничения:" & vbCrLf
s = s & "[LIST]• Макрос не работает без открытого активного документа в CorelDRAW." & vbCrLf
s = s & "[LIST]• Не поддерживаются видеокарты AMD, Intel и NVIDIA с объёмом памяти менее 11,5 ГБ." & vbCrLf
s = s & "[LIST]• Генерация выполняется локально на GPU (обычно занимает 15–60 секунд на один вариант)." & vbCrLf
s = s & "[LIST]• Не закрывайте CorelDRAW принудительно во время работы нейросети." & vbCrLf
s = s & "[H1]2. Подготовка исходных данных (Входные параметры)" & vbCrLf
s = s & "[LIST]1. Активный документ CorelDRAW: откройте существующий макет или создайте новый лист." & vbCrLf
s = s & "[LIST]2. Текстовый запрос (промт): сформулируйте описание объекта на русском, английском или китайском языке (Ollama автоматически переведёт и адаптирует запрос)." & vbCrLf
s = s & "[LIST]3. Объект-референс (опционально): выделите объект или группу на листе, если нужно скопировать их цветовую палитру и габариты." & vbCrLf
s = s & "[H1]3. Интерфейс и элементы управления" & vbCrLf
s = s & "Запуск выполняется кнопкой «Lenkov AI Vector» на панели Standard или через Инструменты -> Сценарии -> Диспетчер сценариев (Alt + Shift + F11) -> Lenkov_AIVector -> ShowAIGenerator." & vbCrLf
s = s & "[H2]Вкладка «Генерация»:" & vbCrLf
s = s & "[LIST]• Пресет стиля — шаблоны запроса (иллюстрация, иконка, логотип, орнамент, чертёж)." & vbCrLf
s = s & "[LIST]• Описание объекта — текстовое поле для ввода промта." & vbCrLf
s = s & "[LIST]• Модель ComfyUI / Обновить — выбор модели из diffusion_models (по умолчанию flux-2-klein-9b-Q5_K_M.gguf)." & vbCrLf
s = s & "[LIST]• LoRA стиль и Сила LoRA — выбор стилистического модуля (например, lineart_flux.safetensors) и его веса (0.0–1.5)." & vbCrLf
s = s & "[LIST]• Режим / Палитра цветов — от 2 цветов (Трафарет) до 64 цветов или «Центральная линия (Лазер / Гравировка)»." & vbCrLf
s = s & "[LIST]• Цветовая модель — CMYK (Для печати) или RGB (Для экрана / Лазера)." & vbCrLf
s = s & "[LIST]• Вариантов и Учитывать стиль и размер выделения — число копий и привязка к выделению." & vbCrLf
s = s & "[H2]Вкладка «Настройки»:" & vbCrLf
s = s & "[LIST]• Язык интерфейса — мгновенное переключение между English, Русский и китайским языком." & vbCrLf
s = s & "[LIST]• Пути к компонентам — папки проекта, ollama.exe, моделей Ollama, run_nvidia_gpu.bat и воркфлоу .json." & vbCrLf
s = s & "[LIST]• Параметры трассировки — удаление белого фона, фильтр мусора (0–128), сглаживание углов (0–180), сглаживание и толщина осевых линий (мм)." & vbCrLf
s = s & "[LIST]• Обслуживание — Сохранить настройки, Открыть папку SVG, Очистить буфер и логи, Остановить серверы AI, Проверить обновления." & vbCrLf
s = s & "[LIST]• Блок поддержки проекта — открывается после 10 успешных генераций." & vbCrLf
s = s & "[H1]4. Пошаговый алгоритм работы (Основной сценарий)" & vbCrLf
s = s & "[H2]Сценарий А. Цветной вектор по описанию:" & vbCrLf
s = s & "[LIST]1. Откройте документ в CorelDRAW 2026 и запустите Lenkov AI Vector." & vbCrLf
s = s & "[LIST]2. Выберите пресет стиля и допишите описание объекта (например: «рыжий лис в наушниках на белом фоне»)." & vbCrLf
s = s & "[LIST]3. Укажите число цветов (4–8 для иконок/логотипов, 16–32 для сложных иллюстраций) и цветовую модель (CMYK / RGB)." & vbCrLf
s = s & "[LIST]4. Нажмите «Сгенерировать» и дождитесь завершения работы в строке состояния." & vbCrLf
s = s & "[H2]Сценарий Б. Чертёж для лазера / гравировки (Центральная линия):" & vbCrLf
s = s & "[LIST]1. В списке «Режим / Палитра цветов» выберите «Центральная линия (Лазер / Гравировка)» (макрос сам подключит flux1-schnell и LoRA lineart_flux)." & vbCrLf
s = s & "[LIST]2. Введите описание контурного объекта и нажмите «Сгенерировать»." & vbCrLf
s = s & "[H2]Сценарий В. Копирование стиля и размера выделения:" & vbCrLf
s = s & "[LIST]1. Выделите образец на странице CorelDRAW и поставьте галочку «Учитывать стиль и размер выделения»." & vbCrLf
s = s & "[LIST]2. Введите описание нового объекта и нажмите «Сгенерировать»." & vbCrLf
s = s & "[WARN]Внимание!" & vbCrLf
s = s & "• При первом запуске инициализация сервера ComfyUI занимает 30–60 секунд — не закрывайте окно макроса." & vbCrLf
s = s & "• После работы нажмите «Остановить серверы AI» на вкладке Настройки, чтобы освободить видеопамять (VRAM)." & vbCrLf
s = s & "• Кнопка «Очистить буфер и логи» безвозвратно удаляет промежуточные SVG из папки output." & vbCrLf
s = s & "[H1]5. Ожидаемый результат (Выходные данные)" & vbCrLf
s = s & "[LIST]• На листе CorelDRAW создаётся редактируемая векторная группа кривых в палитре CMYK или RGB (при нескольких вариантах объекты выстраиваются в ряд с шагом 10 мм)." & vbCrLf
s = s & "[LIST]• В режиме «Центральная линия» строятся осевые кривые без заливки с толщиной абриса 0.5 мм." & vbCrLf
s = s & "[LIST]• Исходные файлы .svg сохраняются на диск в папку проекта:" & vbCrLf
s = s & "[CODE]%APPDATA%\Lenkov_AIVector\output" & vbCrLf
s = s & "[H1]6. Частые ошибки и предупреждения (FAQ)" & vbCrLf
s = s & "[H2]Ошибка «Сначала откройте документ в CorelDRAW»:" & vbCrLf
s = s & "[LIST]Создайте новый документ (Ctrl + N) или откройте существующий .cdr, затем повторите запуск." & vbCrLf
s = s & "[H2]«Модели не найдены в diffusion_models»:" & vbCrLf
s = s & "[LIST]Проверьте путь к run_nvidia_gpu.bat на вкладке Настройки, нажмите «Сохранить настройки» и «Обновить»." & vbCrLf
s = s & "[H2]«Таймаут запуска ComfyUI (90 сек)»:" & vbCrLf
s = s & "[LIST]Нажмите «Остановить серверы AI», подождите 5 секунд и запустите генерацию снова. Подробности смотрите в logs\ai_log.txt." & vbCrLf
s = s & "[H2]Как отменить вставку сгенерированного вектора?" & vbCrLf
s = s & "[LIST]Каждый вариант импортируется единой группой команд («AI Vector 1»), поэтому отменяется стандартным нажатием Ctrl + Z."
ElseIf lang = "ZH" Then
s = "[H1]1. " & U("5B8F698289C84E0E89C4683C") & vbCrLf
s = s & "[LIST]- " & U("540D79F04E0E7248672CFF1A") & "Lenkov AI Vector v" & APP_VERSION & vbCrLf
s = s & "[LIST]- " & U("529F80FD75289014FF1A5728") & " CorelDRAW 2026 " & U("4E2D6839636E6587672C63CF8FF0621690094E2D5BF98C61672C5730751F621053EF7F168F917684") & " SVG " & U("77E291CF56FEFF0C652F6301") & " CMYK/RGB " & U("4E0E6FC0514996D5523B4E2D5FC37EBF6A215F0F3002") & vbCrLf
s = s & "[LIST]- " & U("8F6F786C4EF689816C42FF1A") & "Windows 10/11 (x64), CorelDRAW 2026 (VBA), NVIDIA GPU (>= 11.5 GB VRAM), Ollama (qwen2.5-coder:7b), ComfyUI Portable." & vbCrLf
s = s & "[H2]" & U("4F7F752896505236FF1A") & vbCrLf
s = s & "[LIST]- " & U("5FC5987B5728") & " CorelDRAW " & U("4E2D62535F006D3B52A865876863540E624D80FD8FD0884C3002") & vbCrLf
s = s & "[LIST]- " & U("4E0D652F6301") & " AMD / Intel " & U("663E53616216663E5B585C0F4E8E") & " 11.5 GB " & U("7684") & " NVIDIA " & U("663E53613002") & vbCrLf
s = s & "[LIST]- " & U("672C5730751F6210901F5EA653D651B34E8E663E5361602780FDFF08901A5E38") & " 15-60 " & U("79D2FF093002") & vbCrLf
s = s & "[H1]2. " & U("51C659078F9351656570636E") & vbCrLf
s = s & "[LIST]1. " & U("62535F00621665B05EFA") & " CorelDRAW 2026 " & U("658768633002") & vbCrLf
s = s & "[LIST]2. " & U("8F9351654E2D658730014FC46587621682F1658763CF8FF0FF08") & "Ollama " & U("5C0681EA52A87FFB8BD15E764F18531663D0793A8BCDFF093002") & vbCrLf
s = s & "[LIST]3. " & U("53EF9009FF1A5728987597624E0A90094E2D53C280035BF98C614EE5590D52365176914D82724E0E5C3A5BF83002") & vbCrLf
s = s & "[H1]3. " & U("754C97624E0E63A74EF68BF4660E") & vbCrLf
s = s & "[H2]" & U("300C751F6210300D900998795361FF1A") & vbCrLf
s = s & "[LIST]- " & U("98CE683C98848BBEFF1A63D04F9B63D2753B300156FE6807300168075FD7300156FE68484E0E53557EBF5DE57A0B56FE6A21677F3002") & vbCrLf
s = s & "[LIST]- " & U("6A21578B4E0E") & " LoRA" & U("FF1A900962E9") & " ComfyUI " & U("6A21578B53CA") & " LoRA " & U("98CE683C5F3A5EA6FF08") & "0.0-1.5" & U("FF093002") & vbCrLf
s = s & "[LIST]- " & U("77E291CF6A215F0F") & " / " & U("989C8272657091CFFF1A") & "2-64 " & U("82726216300C4E2D5FC37EBF8FFD8E2AFF086FC051492F96D5523BFF09300D3002") & vbCrLf
s = s & "[LIST]- " & U("82725F697A7A95F4FF1A") & "CMYK" & U("FF08537052374E137528FF096216") & " RGB" & U("FF085C4F5E552F6FC05149FF093002") & vbCrLf
s = s & "[H2]" & U("300C8BBE7F6E300D900998795361FF1A") & vbCrLf
s = s & "[LIST]- " & U("754C97628BED8A00FF1A5728") & " English" & U("30014FC48BED548C7B804F534E2D65874E4B95F4537365F6520763623002") & vbCrLf
s = s & "[LIST]- " & U("8DEF5F844E0E8FFD8E2A53C26570FF1A914D7F6E") & " Ollama / ComfyUI " & U("8DEF5F843001674270B98FC76EE4300162D089D25E736ED1548C4E2D5FC37EBF5BBD5EA63002") & vbCrLf
s = s & "[LIST]- " & U("652F6301672C987976EEFF1A6210529F751F6210") & " 10 " & U("5F2056FE7247540E81EA52A889E39501663E793A3002") & vbCrLf
s = s & "[H1]4. " & U("64CD4F5C6B659AA4") & vbCrLf
s = s & "[LIST]1. " & U("5728") & " CorelDRAW 2026 " & U("4E2D62535F00658768635E76542F52A8") & " Lenkov AI Vector" & U("3002") & vbCrLf
s = s & "[LIST]2. " & U("900962E998848BBE5E768F9351655BF98C6163CF8FF0FF0C8BBE7F6E989C8272657091CF548C82725F697A7A95F43002") & vbCrLf
s = s & "[LIST]3. " & U("598297006FC0514996D5523BFF0C8BF7900962E9300C4E2D5FC37EBF8FFD8E2A300D6A215F0F3002") & vbCrLf
s = s & "[LIST]4. " & U("70B951FB300C751F621077E291CF56FE300D5E767B495F855B8C62103002") & vbCrLf
s = s & "[WARN]" & U("6CE8610FFF01") & vbCrLf
s = s & "- " & U("99966B21542F52A8") & " ComfyUI " & U("97008981") & " 30-60 " & U("79D2FF0C8BF752FF517395ED7A9753E33002") & vbCrLf
s = s & "- " & U("4F7F75285B8C6BD5540E8BF770B951FB300C505C6B62") & " AI " & U("670D52A1300D4EE591CA653E663E5B58") & " (VRAM)" & U("3002") & vbCrLf
s = s & "[H1]5. " & U("9884671F7ED3679C") & vbCrLf
s = s & "[LIST]- " & U("5728") & " CorelDRAW " & U("987597624E2D5FC3521B5EFA53EF7F168F917684") & " CMYK/RGB " & U("77E291CF7EC4FF08591A4E2A53D84F536C345E7395F48DDD") & " 10 mm" & U("FF093002") & vbCrLf
s = s & "[LIST]- " & U("539F59CB") & " .svg " & U("65874EF64FDD5B585728FF1A") & vbCrLf
s = s & "[CODE]%APPDATA%\Lenkov_AIVector\output" & vbCrLf
s = s & "[H1]6. " & U("5E3889C195EE98984E0E6545969C639267E5") & vbCrLf
s = s & "[LIST]- " & U("63D0793A300C8BF7514862535F0065876863300DFF1A8BF76309") & " Ctrl + N " & U("65B05EFA65876863540E91CD8BD53002") & vbCrLf
s = s & "[LIST]- " & U("672A627E52306A21578BFF1A8BF757288BBE7F6E4E2D68C067E5") & " run_nvidia_gpu.bat " & U("8DEF5F845E764FDD5B583002") & vbCrLf
s = s & "[LIST]- " & U("64A49500751F62107ED3679CFF1A5728") & " CorelDRAW " & U("4E2D6309") & " Ctrl + Z " & U("537353EF4E00952E64A495003002")
Else
s = "[H1]1. Macro Passport" & vbCrLf
s = s & "[LIST]• Name & Version: Lenkov AI Vector, version " & APP_VERSION & "." & vbCrLf
s = s & "[LIST]• Purpose: Local AI generation and auto-tracing of vector illustrations, icons, logos, seamless patterns, and single-line CAD/laser engraving paths inside CorelDRAW 2026 from text prompts or selected reference objects." & vbCrLf
s = s & "[LIST]• Supported Software: Windows 10 / 11 (x64), CorelDRAW 2026 with VBA support." & vbCrLf
s = s & "[LIST]• Hardware & Servers: Discrete NVIDIA GPU (>= 11.5 GB VRAM), local Ollama (qwen2.5-coder:7b) and ComfyUI Portable (flux-2-klein-9b / flux1-schnell)." & vbCrLf
s = s & "[H2]Limitations:" & vbCrLf
s = s & "[LIST]• Requires an active open document in CorelDRAW." & vbCrLf
s = s & "[LIST]• AMD, Intel, and NVIDIA GPUs with less than 11.5 GB VRAM are not supported." & vbCrLf
s = s & "[LIST]• Local GPU generation typically takes 15–60 seconds per variant." & vbCrLf
s = s & "[LIST]• Do not force-close CorelDRAW while generation is in progress." & vbCrLf
s = s & "[H1]2. Input Preparation" & vbCrLf
s = s & "[LIST]1. Active CorelDRAW Document: Open an existing layout or create a new page." & vbCrLf
s = s & "[LIST]2. Text Prompt: Enter a description in Russian, English, or Chinese (Ollama translates and optimizes it automatically)." & vbCrLf
s = s & "[LIST]3. Reference Object (Optional): Select an object or group on the page to inherit its color palette and dimensions." & vbCrLf
s = s & "[H1]3. Interface & Controls" & vbCrLf
s = s & "Launch via the 'Lenkov AI Vector' button on the Standard toolbar or Tools -> Scripts -> Scripts Manager (Alt + Shift + F11) -> Lenkov_AIVector -> ShowAIGenerator." & vbCrLf
s = s & "[H2]'Generate' Tab:" & vbCrLf
s = s & "[LIST]• Style Preset — Quick prompt templates (Illustration, Icon, Logo, Pattern, CAD/Laser)." & vbCrLf
s = s & "[LIST]• Prompt / Description — Input field for your description." & vbCrLf
s = s & "[LIST]• ComfyUI Model / Refresh — Select diffusion model (default: flux-2-klein-9b-Q5_K_M.gguf)." & vbCrLf
s = s & "[LIST]• LoRA Style & Strength — Select style LoRA (e.g. lineart_flux.safetensors) and weight (0.0–1.5)." & vbCrLf
s = s & "[LIST]• Vector Mode / Colors — 2 to 64 colors or 'Centerline Trace (Laser / Engraving)'." & vbCrLf
s = s & "[LIST]• Color Space — CMYK (Print Ready) or RGB (Screen / Laser)." & vbCrLf
s = s & "[LIST]• Variants & Match Selected Style — Number of copies and reference matching." & vbCrLf
s = s & "[H2]'Settings' Tab:" & vbCrLf
s = s & "[LIST]• Interface Language — Instant switch between English, Russian, and Simplified Chinese." & vbCrLf
s = s & "[LIST]• Component Paths — Project root, ollama.exe, Ollama models, run_nvidia_gpu.bat, and workflow .json." & vbCrLf
s = s & "[LIST]• Tracing Parameters — Remove white background, despeckle filter (0–128), corner threshold (0–180), centerline smoothing & width (mm)." & vbCrLf
s = s & "[LIST]• Maintenance — Save Settings, Open SVG Folder, Clear Buffer & Logs, Stop AI Servers, Check for Updates." & vbCrLf
s = s & "[LIST]• Support the Project block — Unlocks after 10 successful generations." & vbCrLf
s = s & "[H1]4. Step-by-Step Workflow" & vbCrLf
s = s & "[H2]Scenario A. Color Vector from Text:" & vbCrLf
s = s & "[LIST]1. Open a document in CorelDRAW 2026 and launch Lenkov AI Vector." & vbCrLf
s = s & "[LIST]2. Choose a Style Preset and complete the object description (e.g., 'red fox wearing headphones on white background')." & vbCrLf
s = s & "[LIST]3. Select color count (4–8 for icons/logos, 16–32 for detailed artwork) and Color Space (CMYK / RGB)." & vbCrLf
s = s & "[LIST]4. Click 'Generate Vector' and wait for completion in the status bar." & vbCrLf
s = s & "[H2]Scenario B. Laser / Engraving Blueprint (Centerline):" & vbCrLf
s = s & "[LIST]1. Select 'Centerline Trace (Laser / Engraving)' in Vector Mode (auto-switches to flux1-schnell + lineart_flux LoRA)." & vbCrLf
s = s & "[LIST]2. Describe the line drawing and click 'Generate Vector'." & vbCrLf
s = s & "[H2]Scenario C. Match Selected Object Style & Size:" & vbCrLf
s = s & "[LIST]1. Select a sample object on the page and check 'Match selected object style & size'." & vbCrLf
s = s & "[LIST]2. Enter your prompt and click 'Generate Vector'." & vbCrLf
s = s & "[WARN]Warning!" & vbCrLf
s = s & "• First-time ComfyUI server startup takes 30–60 seconds — do not close the macro window." & vbCrLf
s = s & "• Click 'Stop AI Servers' in Settings after finishing to release GPU VRAM." & vbCrLf
s = s & "• 'Clear Buffer & Logs' permanently deletes intermediate SVGs from the output folder." & vbCrLf
s = s & "[H1]5. Expected Output" & vbCrLf
s = s & "[LIST]• An editable CMYK or RGB vector curve group is placed at the page center (multiple variants are arranged horizontally with a 10 mm gap)." & vbCrLf
s = s & "[LIST]• Centerline mode creates unfilled single-path curves with a 0.5 mm outline." & vbCrLf
s = s & "[LIST]• Raw .svg files are saved to the output directory:" & vbCrLf
s = s & "[CODE]%APPDATA%\Lenkov_AIVector\output" & vbCrLf
s = s & "[H1]6. Troubleshooting & FAQ" & vbCrLf
s = s & "[H2]'Please open a CorelDRAW document first':" & vbCrLf
s = s & "[LIST]Create a new document (Ctrl + N) or open an existing .cdr file before running." & vbCrLf
s = s & "[H2]'No models found in diffusion_models':" & vbCrLf
s = s & "[LIST]Verify the path to run_nvidia_gpu.bat in Settings, click 'Save Settings', then click 'Refresh'." & vbCrLf
s = s & "[H2]'ComfyUI startup timeout (90s)':' & vbCrLf"
s = s & "[LIST]Click 'Stop AI Servers', wait 5 seconds, and retry. Check logs\ai_log.txt for details." & vbCrLf
s = s & "[H2]How to undo a generated vector?" & vbCrLf
s = s & "[LIST]Each variant is imported as a single undo group ('AI Vector 1'), so press Ctrl + Z in CorelDRAW."
End If
GetFullUserGuideMarkup = s
End Function

