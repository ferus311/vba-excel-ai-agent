Option Explicit

' Memory-enabled bridge protocol on AI_BRIDGE sheet:
' A1: request id
' A2: user prompt
' A3: status (pending/done/error)
' A4: AI response
' A5: error message
' B3: model
' B4: temperature
' B6: prevU (previous user message)
' B7: prevA (previous assistant message)
' B9: short memory (recent detailed turns)
' B10: long memory (older archived context)

Private Const BRIDGE_SHEET_NAME As String = "AI_BRIDGE"
Private Const OPENAI_ENDPOINT As String = "https://api.openai.com/v1/chat/completions"
Private Const OPENAI_API_KEY_LOCAL As String = "" ' Set your API key here if needed.
Private Const DEFAULT_SYSTEM_PROMPT As String = "You are a helpful Excel assistant. Keep answers concise and practical."
Private Const DEFAULT_MODEL As String = "gpt-4o-mini"
Private Const DEFAULT_TEMPERATURE As Double = 0.2
Private Const DEFAULT_MAX_TOKENS As Long = 4096
Private Const DEFAULT_TIMEOUT_SECONDS As Long = 120
Private Const MAX_MEMORY_CHARS As Long = 3000
Private Const MAX_SHORT_MEMORY_CHARS As Long = 6000
Private Const MAX_LONG_MEMORY_CHARS As Long = 8000
Private Const LONG_MEMORY_APPEND_CHARS As Long = 2500
Private Const MAX_PROMPT_INPUT_CHARS As Long = 6000
Private Const MAX_PROMPT_WITH_CONTEXT_CHARS As Long = 18000
Private Const MAX_EXTERNAL_CONTEXT_CHARS As Long = 10000
Private Const MAX_SUMMARY_SHEETS As Long = 8
Private Const MAX_PREVIEW_ROWS As Long = 20
Private Const MAX_PREVIEW_COLS As Long = 10
Private Const MAX_CELL_CHARS As Long = 220
Private Const MAX_FOLDER_FILES_TO_SUMMARIZE As Long = 2

' True  = call Add-in: Application.Run("ChatGPT", ...)
' False = call OpenAI API directly with API key
Private Const USE_ADDIN_CHATGPT As Boolean = True

Public Sub LaunchChatMVP()
    On Error GoTo EH

    EnsureBridgeSheetMemory

    Dim htaPath As String
    htaPath = ThisWorkbook.Path & "\chatbot-ui.hta"

    If Dir$(htaPath) = "" Then
        MsgBox "File not found: " & htaPath, vbExclamation
        Exit Sub
    End If

    Shell "mshta.exe """ & htaPath & "?wb=" & UrlEncodeMemory(ThisWorkbook.FullName) & """", vbNormalFocus
    Exit Sub

EH:
    MsgBox "LaunchChatMVP error: " & Err.Description, vbCritical
End Sub

Public Sub AI_ProcessBridgeRequest()
    On Error GoTo EH

    Dim ws As Worksheet
    Set ws = EnsureBridgeSheetMemory()

    Dim reqId As String
    Dim prompt As String
    Dim userPrompt As String
    Dim aiPrompt As String
    Dim externalPath As String
    Dim externalContext As String
    Dim externalLoadStatus As String
    reqId = Trim$(CStr(ws.Range("A1").Value))
    prompt = Trim$(CStr(ws.Range("A2").Value))

    If Len(prompt) = 0 Then
        ws.Range("A3").Value = "error"
        ws.Range("A5").Value = "Prompt is empty."
        WriteBridgeSignalMemory ws, reqId, "error", "Prompt is empty."
        Exit Sub
    End If

    If LCase$(Trim$(CStr(ws.Range("A3").Value))) = "canceled" Then
        ws.Range("A5").Value = "Canceled by user."
        WriteBridgeSignalMemory ws, reqId, "canceled", "Canceled by user."
        Exit Sub
    End If

    ws.Range("A3").Value = "pending"
    ws.Range("A4").Value = ""
    ws.Range("A5").Value = ""

    Dim prevU As String
    Dim prevA As String
    Dim shortMemoryText As String
    Dim longMemoryText As String
    Dim shortCombined As String
    Dim shortUpdated As String
    Dim archivedChunk As String
    prevU = Trim$(CStr(ws.Range("B6").Value))
    prevA = Trim$(CStr(ws.Range("B7").Value))
    shortMemoryText = Trim$(CStr(ws.Range("B9").Value))
    longMemoryText = Trim$(CStr(ws.Range("B10").Value))

    userPrompt = TrimToMax(prompt, MAX_PROMPT_INPUT_CHARS)
    aiPrompt = userPrompt
    externalLoadStatus = "No external path detected in prompt."

    externalPath = ExtractExcelPathFromPrompt(userPrompt)
    If Len(externalPath) > 0 Then
        externalContext = BuildExternalWorkbookContext(externalPath)
        If Len(externalContext) > 0 Then
            If Left$(externalContext, 7) = "[ERROR]" Then
                externalLoadStatus = externalContext
            Else
                externalLoadStatus = "Loaded external workbook context from: " & externalPath
                aiPrompt = aiPrompt & vbCrLf & vbCrLf & _
                           "External workbook context (auto-loaded from provided path):" & vbCrLf & _
                           externalContext & vbCrLf & vbCrLf & _
                           "Important: The preview above is already loaded locally by VBA from the user's file path. " & _
                           "Do not say you cannot access local files. Use this preview to answer, and state any limitations clearly."
            End If
        End If
    Else
        externalPath = ExtractFolderPathFromPrompt(userPrompt)
        If Len(externalPath) > 0 Then
            externalContext = BuildExternalFolderContext(externalPath)
        End If

        If Len(externalContext) > 0 Then
            If Left$(externalContext, 7) = "[ERROR]" Then
                externalLoadStatus = externalContext
            Else
                externalLoadStatus = "Loaded external workbook context from folder: " & externalPath
                aiPrompt = aiPrompt & vbCrLf & vbCrLf & _
                           "External workbook context (auto-loaded from provided path):" & vbCrLf & _
                           externalContext & vbCrLf & vbCrLf & _
                           "Important: The preview above is already loaded locally by VBA from the user's file path. " & _
                           "Do not say you cannot access local files. Use this preview to answer, and state any limitations clearly."
            End If
        End If
    End If

    ws.Range("B11").Value = externalLoadStatus

    aiPrompt = LimitTextForPrompt(aiPrompt, MAX_PROMPT_WITH_CONTEXT_CHARS)

    Dim response As String
    If USE_ADDIN_CHATGPT Then
        response = CallChatGPTWithMemory(aiPrompt, prevU, prevA, shortMemoryText, longMemoryText)
    Else
        response = CallOpenAIWithMemoryAPI(aiPrompt, prevU, prevA, shortMemoryText, longMemoryText)
    End If

    If LCase$(Trim$(CStr(ws.Range("A3").Value))) = "canceled" Then
        ws.Range("A5").Value = "Canceled by user."
        WriteBridgeSignalMemory ws, reqId, "canceled", "Canceled by user."
        Exit Sub
    End If

    ws.Range("A1").Value = reqId
    ws.Range("A3").Value = "done"
    ws.Range("A4").Value = response
    ws.Range("A5").Value = ""
    WriteBridgeSignalMemory ws, reqId, "done", response

    ' Keep short rolling memory to avoid oversized prompt payload.
    ws.Range("B6").Value = TrimToMax(userPrompt, MAX_MEMORY_CHARS)
    ws.Range("B7").Value = TrimToMax(response, MAX_MEMORY_CHARS)

    shortCombined = AppendMemoryTurn(shortMemoryText, userPrompt, response)
    shortUpdated = TrimToMax(shortCombined, MAX_SHORT_MEMORY_CHARS)
    archivedChunk = ""
    If Len(shortCombined) > Len(shortUpdated) Then
        archivedChunk = Left$(shortCombined, Len(shortCombined) - Len(shortUpdated))
    End If

    ws.Range("B9").Value = shortUpdated
    ws.Range("B10").Value = UpdateLongMemoryText(longMemoryText, archivedChunk, MAX_LONG_MEMORY_CHARS)
    Exit Sub

EH:
    ws.Range("A3").Value = "error"
    ws.Range("A5").Value = Err.Description
    WriteBridgeSignalMemory ws, reqId, "error", Err.Description
End Sub

Public Sub AI_QueueBridgeRequest()
    On Error GoTo EH

    Dim ws As Worksheet
    Set ws = EnsureBridgeSheetMemory()

    Dim prompt As String
    prompt = Trim$(CStr(ws.Range("A2").Value))

    If Len(prompt) = 0 Then
        ws.Range("A3").Value = "error"
        ws.Range("A5").Value = "Prompt is empty."
        WriteBridgeSignalMemory ws, Trim$(CStr(ws.Range("A1").Value)), "error", "Prompt is empty."
        Exit Sub
    End If

    ws.Range("A3").Value = "queued"
    ws.Range("A4").Value = ""
    ws.Range("A5").Value = ""

    ' Schedule on next second so caller returns immediately and UI can keep responding.
    Application.OnTime Now + TimeValue("00:00:01"), "AI_ProcessBridgeRequest"
    Exit Sub

EH:
    ws.Range("A3").Value = "error"
    ws.Range("A5").Value = Err.Description
    WriteBridgeSignalMemory ws, Trim$(CStr(ws.Range("A1").Value)), "error", Err.Description
End Sub

Public Sub AI_ClearChatMemory()
    Dim ws As Worksheet
    Set ws = EnsureBridgeSheetMemory()

    ws.Range("B6").Value = ""
    ws.Range("B7").Value = ""
    ws.Range("B9").Value = ""
    ws.Range("B10").Value = ""
    ws.Range("A5").Value = "Memory cleared."
End Sub

Private Function CallChatGPTWithMemory(ByVal fullPrompt As String, ByVal prevU As String, ByVal prevA As String, _
                                       ByVal shortMemoryText As String, ByVal longMemoryText As String) As String
    Dim modelName As String
    Dim temperature As Double
    Dim composedPrompt As String
    Dim firstErr As String
    Dim secondErr As String

    modelName = GetModelNameMemory()
    temperature = GetTemperatureMemory()
    composedPrompt = BuildPromptWithRollingMemory(fullPrompt, prevU, prevA, shortMemoryText, longMemoryText)

    On Error Resume Next
    CallChatGPTWithMemory = CStr(Application.Run("ChatGPT", composedPrompt, , temperature, DEFAULT_MAX_TOKENS, DEFAULT_TIMEOUT_SECONDS, modelName))

    If Err.Number <> 0 Then
        firstErr = Err.Description
        Err.Clear
        CallChatGPTWithMemory = CStr(Application.Run("ChatGPT", composedPrompt, , temperature, DEFAULT_MAX_TOKENS, DEFAULT_TIMEOUT_SECONDS))
    End If

    If Err.Number <> 0 Then
        secondErr = Err.Description
        Err.Clear
        CallChatGPTWithMemory = CStr(Application.Run("ChatGPT", composedPrompt))
    End If

    If Err.Number <> 0 Then
        Dim errText As String
        errText = Err.Description
        Err.Clear
        On Error GoTo 0
        Err.Raise vbObjectError + 2010, "CallChatGPTWithMemory", _
                  "ChatGPT memory call failed: " & errText & _
                  ". Fallback results -> model signature: " & firstErr & _
                  "; no-model signature: " & secondErr & _
                  ". Check Add-in installation, macro security, and ChatGPT macro signature support."
    End If
    On Error GoTo 0

    If Len(Trim$(CallChatGPTWithMemory)) = 0 Then
        Err.Raise vbObjectError + 2011, "CallChatGPTWithMemory", "ChatGPT Add-in returned empty response."
    End If
End Function

Private Function BuildPromptWithRollingMemory(ByVal fullPrompt As String, ByVal prevU As String, ByVal prevA As String, _
                                              ByVal shortMemoryText As String, ByVal longMemoryText As String) As String
    Dim parts As String
    parts = ""

    If Len(Trim$(longMemoryText)) > 0 Then
        parts = parts & "Long-term memory (older context):" & vbCrLf & TrimToMax(longMemoryText, MAX_LONG_MEMORY_CHARS) & vbCrLf & vbCrLf
    End If

    If Len(Trim$(shortMemoryText)) > 0 Then
        parts = parts & "Short-term memory (recent turns):" & vbCrLf & TrimToMax(shortMemoryText, MAX_SHORT_MEMORY_CHARS) & vbCrLf & vbCrLf
    End If

    If Len(Trim$(prevU)) > 0 Then
        parts = parts & "Previous user message:" & vbCrLf & TrimToMax(prevU, MAX_MEMORY_CHARS) & vbCrLf & vbCrLf
    End If

    If Len(Trim$(prevA)) > 0 Then
        parts = parts & "Previous assistant message:" & vbCrLf & TrimToMax(prevA, MAX_MEMORY_CHARS) & vbCrLf & vbCrLf
    End If

    BuildPromptWithRollingMemory = parts & "Current user request:" & vbCrLf & fullPrompt
End Function

Private Function CallOpenAIWithMemoryAPI(ByVal fullPrompt As String, ByVal prevU As String, ByVal prevA As String, _
                                         ByVal shortMemoryText As String, ByVal longMemoryText As String) As String
    Dim apiKey As String
    Dim modelName As String
    Dim temperature As Double

    apiKey = GetApiKeyMemory()
    If Len(apiKey) = 0 Then
        Err.Raise vbObjectError + 2020, "CallOpenAIWithMemoryAPI", _
                  "Missing OPENAI_API_KEY (environment variable) or value in AI_BRIDGE!B2."
    End If

    modelName = GetModelNameMemory()
    temperature = GetTemperatureMemory()

    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")

    Dim requestBody As String
    requestBody = BuildOpenAIRequestBody(fullPrompt, prevU, prevA, shortMemoryText, longMemoryText, modelName, temperature)

    http.Open "POST", OPENAI_ENDPOINT, False
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "Authorization", "Bearer " & apiKey
    http.send requestBody

    If CLng(http.Status) < 200 Or CLng(http.Status) >= 300 Then
        Err.Raise vbObjectError + 2021, "CallOpenAIWithMemoryAPI", _
                  "OpenAI API HTTP error " & CStr(http.Status) & ": " & Left$(CStr(http.responseText), 500)
    End If

    CallOpenAIWithMemoryAPI = ParseAssistantMessageMemory(CStr(http.responseText))
    If Len(Trim$(CallOpenAIWithMemoryAPI)) = 0 Then
        Err.Raise vbObjectError + 2022, "CallOpenAIWithMemoryAPI", _
                  "Unable to parse assistant content from API response."
    End If
End Function

Private Function BuildOpenAIRequestBody(ByVal fullPrompt As String, ByVal prevU As String, ByVal prevA As String, _
                                        ByVal shortMemoryText As String, ByVal longMemoryText As String, _
                                        ByVal modelName As String, ByVal temperature As Double) As String
    Dim messagesJson As String
    messagesJson = "{""role"": ""system"", ""content"": """ & JsonEscapeMemory(DEFAULT_SYSTEM_PROMPT) & """}"

    If Len(Trim$(longMemoryText)) > 0 Then
        messagesJson = messagesJson & ",{""role"": ""system"", ""content"": """ & JsonEscapeMemory("Long-term memory (older context):" & vbCrLf & TrimToMax(longMemoryText, MAX_LONG_MEMORY_CHARS)) & """}"
    End If

    If Len(Trim$(shortMemoryText)) > 0 Then
        messagesJson = messagesJson & ",{""role"": ""system"", ""content"": """ & JsonEscapeMemory("Short-term memory (recent turns):" & vbCrLf & TrimToMax(shortMemoryText, MAX_SHORT_MEMORY_CHARS)) & """}"
    End If

    If Len(Trim$(prevU)) > 0 Then
        messagesJson = messagesJson & ",{""role"": ""user"", ""content"": """ & JsonEscapeMemory(prevU) & """}"
    End If

    If Len(Trim$(prevA)) > 0 Then
        messagesJson = messagesJson & ",{""role"": ""assistant"", ""content"": """ & JsonEscapeMemory(prevA) & """}"
    End If

    messagesJson = messagesJson & ",{""role"": ""user"", ""content"": """ & JsonEscapeMemory(fullPrompt) & """}"

    BuildOpenAIRequestBody = "{""model"": """ & modelName & """, ""messages"": [" & messagesJson & "]" & _
                             ", ""temperature"": " & Replace(CStr(temperature), ",", ".") & _
                             ", ""max_tokens"": " & CStr(DEFAULT_MAX_TOKENS) & "}"
End Function

Private Function ParseAssistantMessageMemory(ByVal jsonText As String) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")

    re.Global = False
    re.IgnoreCase = True
    re.MultiLine = True
    re.Pattern = """content""\s*:\s*""((?:\\.|[^""\\])*)"""

    Dim matches As Object
    Set matches = re.Execute(jsonText)

    If matches.Count = 0 Then
        ParseAssistantMessageMemory = ""
        Exit Function
    End If

    ParseAssistantMessageMemory = JsonUnescapeMemory(matches(0).SubMatches(0))
End Function

Private Function JsonEscapeMemory(ByVal s As String) As String
    Dim t As String
    t = s
    t = Replace(t, "\", "\\")
    t = Replace(t, Chr$(34), Chr$(92) & Chr$(34))
    t = Replace(t, vbCrLf, "\n")
    t = Replace(t, vbCr, "\n")
    t = Replace(t, vbLf, "\n")
    JsonEscapeMemory = t
End Function

Private Function JsonUnescapeMemory(ByVal s As String) As String
    Dim t As String
    t = s
    t = Replace(t, "\n", vbCrLf)
    t = Replace(t, "\r", vbCr)
    t = Replace(t, "\t", vbTab)
    t = Replace(t, Chr$(92) & Chr$(34), Chr$(34))
    t = Replace(t, "\\", Chr$(92))
    JsonUnescapeMemory = t
End Function

Private Function GetApiKeyMemory() As String
    If Len(Trim$(OPENAI_API_KEY_LOCAL)) > 0 Then
        GetApiKeyMemory = Trim$(OPENAI_API_KEY_LOCAL)
        Exit Function
    End If

    Dim keyFromEnv As String
    keyFromEnv = Trim$(Environ$("OPENAI_API_KEY"))
    If Len(keyFromEnv) > 0 Then
        GetApiKeyMemory = keyFromEnv
        Exit Function
    End If

    Dim ws As Worksheet
    Set ws = EnsureBridgeSheetMemory()
    GetApiKeyMemory = Trim$(CStr(ws.Range("B2").Value))
End Function

Private Function GetModelNameMemory() As String
    Dim ws As Worksheet
    Set ws = EnsureBridgeSheetMemory()

    Dim modelValue As String
    modelValue = Trim$(CStr(ws.Range("B3").Value))

    If Len(modelValue) = 0 Then
        modelValue = DEFAULT_MODEL
        ws.Range("B3").Value = modelValue
    End If

    GetModelNameMemory = modelValue
End Function

Private Function GetTemperatureMemory() As Double
    Dim ws As Worksheet
    Set ws = EnsureBridgeSheetMemory()

    Dim temperatureText As String
    temperatureText = Trim$(CStr(ws.Range("B4").Value))

    If Len(temperatureText) = 0 Then
        GetTemperatureMemory = DEFAULT_TEMPERATURE
        ws.Range("B4").Value = CStr(DEFAULT_TEMPERATURE)
        Exit Function
    End If

    If IsNumeric(temperatureText) Then
        GetTemperatureMemory = CDbl(temperatureText)
    Else
        GetTemperatureMemory = DEFAULT_TEMPERATURE
        ws.Range("B4").Value = CStr(DEFAULT_TEMPERATURE)
    End If
End Function

Private Function EnsureBridgeSheetMemory() As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BRIDGE_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = BRIDGE_SHEET_NAME
    End If

    ws.Range("B1").Value = "Config"
    ws.Range("A6").Value = "Prev User"
    ws.Range("A7").Value = "Prev Assistant"
    ws.Range("A8").Value = "Signal File"
    ws.Range("A9").Value = "Short Memory"
    ws.Range("A10").Value = "Long Memory"
    ws.Range("A11").Value = "External Load Status"

    If Len(Trim$(CStr(ws.Range("B3").Value))) = 0 Then
        ws.Range("B3").Value = DEFAULT_MODEL
    End If

    If Len(Trim$(CStr(ws.Range("B4").Value))) = 0 Then
        ws.Range("B4").Value = CStr(DEFAULT_TEMPERATURE)
    End If

    Set EnsureBridgeSheetMemory = ws
End Function

Private Function AppendMemoryTurn(ByVal currentMemory As String, ByVal userText As String, ByVal assistantText As String) As String
    Dim appended As String
    appended = Trim$(currentMemory)

    If Len(appended) > 0 Then
        appended = appended & vbCrLf & vbCrLf & "---" & vbCrLf
    End If

    appended = appended & "User: " & TrimToMax(Trim$(userText), MAX_MEMORY_CHARS) & vbCrLf & _
               "Assistant: " & TrimToMax(Trim$(assistantText), MAX_MEMORY_CHARS)

    AppendMemoryTurn = appended
End Function

Private Function UpdateLongMemoryText(ByVal longMemory As String, ByVal archivedChunk As String, ByVal maxChars As Long) As String
    Dim normalizedLong As String
    Dim normalizedChunk As String

    normalizedLong = Trim$(longMemory)
    normalizedChunk = Trim$(archivedChunk)

    If Len(normalizedChunk) = 0 Then
        UpdateLongMemoryText = TrimToMax(normalizedLong, maxChars)
        Exit Function
    End If

    normalizedChunk = Left$(normalizedChunk, LONG_MEMORY_APPEND_CHARS)

    If Len(normalizedLong) > 0 Then
        normalizedLong = normalizedLong & vbCrLf & vbCrLf & "---" & vbCrLf
    End If

    normalizedLong = normalizedLong & "Archived context:" & vbCrLf & normalizedChunk
    UpdateLongMemoryText = TrimToMax(normalizedLong, maxChars)
End Function

Private Function ExtractExcelPathFromPrompt(ByVal promptText As String) As String
    Dim re As Object
    Dim matches As Object
    Dim candidate As String
    Dim normalizedPrompt As String
    Dim dq As String

    Set re = CreateObject("VBScript.RegExp")
    re.Global = False
    re.IgnoreCase = True
    re.MultiLine = True
    normalizedPrompt = Replace(promptText, "/", "\\")
    dq = Chr$(34)

    re.Pattern = dq & "([A-Za-z]:\\[^" & dq & "\r\n]+?\.(?:xlsx|xlsm|xlsb|xls)|\\\\[^" & dq & "\r\n]+?\.(?:xlsx|xlsm|xlsb|xls))" & dq
    Set matches = re.Execute(normalizedPrompt)
    If matches.Count > 0 Then
        candidate = NormalizePathCandidate(matches(0).SubMatches(0))
        If IsExistingExcelPath(candidate) Then
            ExtractExcelPathFromPrompt = candidate
            Exit Function
        End If
    End If

    re.Pattern = "([A-Za-z]:\\[^\r\n]+?\.(?:xlsx|xlsm|xlsb|xls)|\\\\[^\r\n]+?\.(?:xlsx|xlsm|xlsb|xls))"
    Set matches = re.Execute(normalizedPrompt)
    If matches.Count > 0 Then
        candidate = NormalizePathCandidate(matches(0).SubMatches(0))
        If IsExistingExcelPath(candidate) Then
            ExtractExcelPathFromPrompt = candidate
            Exit Function
        End If
    End If

    ExtractExcelPathFromPrompt = ""
End Function

Private Function ExtractFolderPathFromPrompt(ByVal promptText As String) As String
    Dim re As Object
    Dim matches As Object
    Dim candidate As String
    Dim normalizedPrompt As String
    Dim dq As String

    Set re = CreateObject("VBScript.RegExp")
    re.Global = False
    re.IgnoreCase = True
    re.MultiLine = True
    normalizedPrompt = Replace(promptText, "/", "\\")
    dq = Chr$(34)

    re.Pattern = dq & "([A-Za-z]:\\[^" & dq & "\r\n]+|\\\\[^" & dq & "\r\n]+)" & dq
    Set matches = re.Execute(normalizedPrompt)
    If matches.Count > 0 Then
        candidate = NormalizePathCandidate(matches(0).SubMatches(0))
        If IsExistingFolderPath(candidate) Then
            ExtractFolderPathFromPrompt = candidate
            Exit Function
        End If
    End If

    re.Pattern = "([A-Za-z]:\\\S+|\\\\\S+)"
    Set matches = re.Execute(normalizedPrompt)
    If matches.Count > 0 Then
        candidate = NormalizePathCandidate(matches(0).SubMatches(0))
        If IsExistingFolderPath(candidate) Then
            ExtractFolderPathFromPrompt = candidate
            Exit Function
        End If
    End If

    ExtractFolderPathFromPrompt = ""
End Function

Private Function NormalizePathCandidate(ByVal rawPath As String) As String
    Dim p As String
    Dim dq As String
    p = Trim$(rawPath)
    dq = Chr$(34)

    Do While Len(p) > 0 And (Left$(p, 1) = dq Or Left$(p, 1) = "'" Or Left$(p, 1) = "(")
        p = Mid$(p, 2)
    Loop

    Do While Len(p) > 0 And (Right$(p, 1) = "." Or Right$(p, 1) = "," Or Right$(p, 1) = ";" Or Right$(p, 1) = ")")
        p = Left$(p, Len(p) - 1)
    Loop

    Do While Len(p) > 0 And (Right$(p, 1) = dq Or Right$(p, 1) = "'")
        p = Left$(p, Len(p) - 1)
    Loop

    NormalizePathCandidate = p
End Function

Private Function IsExistingExcelPath(ByVal filePath As String) As Boolean
    If Len(Trim$(filePath)) = 0 Then
        IsExistingExcelPath = False
        Exit Function
    End If

    IsExistingExcelPath = (Len(Dir$(filePath)) > 0)
End Function

Private Function IsExistingFolderPath(ByVal folderPath As String) As Boolean
    On Error GoTo EH

    Dim attrs As Long
    If Len(Trim$(folderPath)) = 0 Then
        IsExistingFolderPath = False
        Exit Function
    End If

    If Len(Dir$(folderPath, vbDirectory)) = 0 Then
        IsExistingFolderPath = False
        Exit Function
    End If

    attrs = GetAttr(folderPath)
    IsExistingFolderPath = ((attrs And vbDirectory) = vbDirectory)
    Exit Function

EH:
    IsExistingFolderPath = False
End Function

Private Function BuildExternalWorkbookContext(ByVal filePath As String) As String
    On Error GoTo EH

    Dim wb As Workbook
    Dim openedHere As Boolean

    Set wb = FindOpenWorkbookByPath(filePath)
    openedHere = False

    If wb Is Nothing Then
        Set wb = Application.Workbooks.Open(filePath, 0, True)
        openedHere = True
    End If

    BuildExternalWorkbookContext = SummarizeWorkbookForPrompt(wb, filePath)

CleanUp:
    On Error Resume Next
    If openedHere Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Exit Function

EH:
    BuildExternalWorkbookContext = "[ERROR] Unable to read external workbook: " & Err.Description
    Resume CleanUp
End Function

Private Function BuildExternalFolderContext(ByVal folderPath As String) As String
    On Error GoTo EH

    Dim contextText As String
    Dim matchedCount As Long
    Dim pickedCount As Long
    Dim fileName As String
    Dim fullPath As String
    Dim ext As Variant
    Dim exts As Variant

    exts = Array("*.xlsx", "*.xlsm", "*.xlsb", "*.xls")
    contextText = "Folder path: " & folderPath & vbCrLf
    matchedCount = 0
    pickedCount = 0

    For Each ext In exts
        fileName = Dir$(folderPath & "\\" & CStr(ext))
        Do While Len(fileName) > 0
            matchedCount = matchedCount + 1
            If pickedCount < MAX_FOLDER_FILES_TO_SUMMARIZE Then
                fullPath = folderPath & "\\" & fileName
                contextText = contextText & vbCrLf & "=== File: " & fileName & " ===" & vbCrLf & _
                              BuildExternalWorkbookContext(fullPath) & vbCrLf
                pickedCount = pickedCount + 1
            End If

            fileName = Dir$()
        Loop
    Next ext

    If matchedCount = 0 Then
        BuildExternalFolderContext = "[ERROR] No Excel files found in folder: " & folderPath
        Exit Function
    End If

    If matchedCount > pickedCount Then
        contextText = contextText & vbCrLf & "[Only first " & CStr(pickedCount) & " Excel files were summarized out of " & CStr(matchedCount) & ".]"
    End If

    BuildExternalFolderContext = LimitTextForPrompt(contextText, MAX_EXTERNAL_CONTEXT_CHARS)
    Exit Function

EH:
    BuildExternalFolderContext = "[ERROR] Unable to read folder: " & Err.Description
End Function

Private Function FindOpenWorkbookByPath(ByVal filePath As String) As Workbook
    Dim wb As Workbook
    Dim normalized As String
    normalized = LCase$(Trim$(filePath))

    For Each wb In Application.Workbooks
        If LCase$(Trim$(wb.FullName)) = normalized Then
            Set FindOpenWorkbookByPath = wb
            Exit Function
        End If
    Next wb
End Function

Private Function SummarizeWorkbookForPrompt(ByVal wb As Workbook, ByVal sourcePath As String) As String
    Dim ws As Worksheet
    Dim parts As String
    Dim sheetCount As Long

    parts = "Workbook path: " & sourcePath & vbCrLf & _
            "Workbook name: " & wb.Name & vbCrLf & _
            "Total sheets: " & CStr(wb.Worksheets.Count) & vbCrLf

    sheetCount = 0
    For Each ws In wb.Worksheets
        sheetCount = sheetCount + 1
        If sheetCount > MAX_SUMMARY_SHEETS Then Exit For

        parts = parts & vbCrLf & SummarizeWorksheetForPrompt(ws)
        If Len(parts) > MAX_EXTERNAL_CONTEXT_CHARS Then Exit For
    Next ws

    If wb.Worksheets.Count > MAX_SUMMARY_SHEETS Then
        parts = parts & vbCrLf & "[Only first " & CStr(MAX_SUMMARY_SHEETS) & " sheets are included in this preview.]"
    End If

    SummarizeWorkbookForPrompt = LimitTextForPrompt(parts, MAX_EXTERNAL_CONTEXT_CHARS)
End Function

Private Function SummarizeWorksheetForPrompt(ByVal ws As Worksheet) As String
    Dim lastRow As Long
    Dim lastCol As Long
    Dim summary As String
    Dim rowIdx As Long
    Dim rowLimit As Long
    Dim headerLine As String

    lastRow = GetWorksheetLastUsedRow(ws)
    lastCol = GetWorksheetLastUsedCol(ws)

    summary = "Sheet: " & ws.Name & vbCrLf

    If lastRow = 0 Or lastCol = 0 Then
        SummarizeWorksheetForPrompt = summary & "- Status: empty sheet" & vbCrLf
        Exit Function
    End If

    summary = summary & "- Used range approx: rows 1.." & CStr(lastRow) & ", cols 1.." & CStr(lastCol) & vbCrLf

    headerLine = BuildRowPreview(ws, 1, lastCol)
    If Len(headerLine) > 0 Then
        summary = summary & "- Header row: " & headerLine & vbCrLf
    End If

    rowLimit = 1 + MAX_PREVIEW_ROWS
    If rowLimit > lastRow Then rowLimit = lastRow
    summary = summary & "- Sample rows:" & vbCrLf

    For rowIdx = 2 To rowLimit
        summary = summary & "  r" & CStr(rowIdx) & ": " & BuildRowPreview(ws, rowIdx, lastCol) & vbCrLf
        If Len(summary) > MAX_EXTERNAL_CONTEXT_CHARS Then Exit For
    Next rowIdx

    If lastRow > rowLimit Then
        summary = summary & "  ... (" & CStr(lastRow - rowLimit) & " more rows not shown)" & vbCrLf
    End If

    SummarizeWorksheetForPrompt = summary
End Function

Private Function GetWorksheetLastUsedRow(ByVal ws As Worksheet) As Long
    Dim foundCell As Range
    On Error Resume Next
    Set foundCell = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0

    If foundCell Is Nothing Then
        GetWorksheetLastUsedRow = 0
    Else
        GetWorksheetLastUsedRow = CLng(foundCell.Row)
    End If
End Function

Private Function GetWorksheetLastUsedCol(ByVal ws As Worksheet) As Long
    Dim foundCell As Range
    On Error Resume Next
    Set foundCell = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    On Error GoTo 0

    If foundCell Is Nothing Then
        GetWorksheetLastUsedCol = 0
    Else
        GetWorksheetLastUsedCol = CLng(foundCell.Column)
    End If
End Function

Private Function BuildRowPreview(ByVal ws As Worksheet, ByVal rowIndex As Long, ByVal lastCol As Long) As String
    Dim colIdx As Long
    Dim colLimit As Long
    Dim textOut As String
    Dim cellText As String

    colLimit = lastCol
    If colLimit > MAX_PREVIEW_COLS Then colLimit = MAX_PREVIEW_COLS

    For colIdx = 1 To colLimit
        cellText = SafeCellText(ws.Cells(rowIndex, colIdx).Text)
        If Len(textOut) > 0 Then textOut = textOut & " | "
        textOut = textOut & cellText
    Next colIdx

    If lastCol > colLimit Then
        textOut = textOut & " | ..."
    End If

    BuildRowPreview = textOut
End Function

Private Function SafeCellText(ByVal rawText As String) As String
    Dim t As String
    t = Replace(rawText, vbCrLf, " ")
    t = Replace(t, vbCr, " ")
    t = Replace(t, vbLf, " ")
    t = Trim$(t)

    If Len(t) = 0 Then t = "(blank)"
    SafeCellText = LimitTextForPrompt(t, MAX_CELL_CHARS)
End Function

Private Function LimitTextForPrompt(ByVal inputText As String, ByVal maxChars As Long) As String
    If Len(inputText) <= maxChars Then
        LimitTextForPrompt = inputText
    Else
        LimitTextForPrompt = Left$(inputText, maxChars) & vbCrLf & "[truncated]"
    End If
End Function

Private Sub WriteBridgeSignalMemory(ByVal ws As Worksheet, ByVal reqId As String, ByVal statusText As String, ByVal messageText As String)
    On Error Resume Next

    Dim signalPath As String
    signalPath = Trim$(CStr(ws.Range("B8").Value))
    If Len(signalPath) = 0 Then Exit Sub

    Dim payload As String
    payload = "reqId=" & reqId & vbCrLf & _
              "status=" & statusText & vbCrLf & _
              "message=" & Replace(Replace(messageText, vbCrLf, "\n"), vbCr, "\n")

    WriteUtf8FileMemory signalPath, payload
End Sub

Private Sub WriteUtf8FileMemory(ByVal filePath As String, ByVal content As String)
    On Error GoTo FallbackAnsi

    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")

    stm.Type = 2 ' adTypeText
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText content
    stm.SaveToFile filePath, 2 ' adSaveCreateOverWrite
    stm.Close
    Exit Sub

FallbackAnsi:
    On Error Resume Next
    Dim ff As Integer
    ff = FreeFile
    Open filePath For Output As #ff
    Print #ff, content
    Close #ff
End Sub

Private Function TrimToMax(ByVal inputText As String, ByVal maxChars As Long) As String
    If Len(inputText) <= maxChars Then
        TrimToMax = inputText
    Else
        TrimToMax = Right$(inputText, maxChars)
    End If
End Function

Private Function UrlEncodeMemory(ByVal s As String) As String
    Dim i As Long
    Dim ch As String
    Dim codePoint As Long
    Dim outText As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        codePoint = AscW(ch)

        If (codePoint >= 48 And codePoint <= 57) Or _
           (codePoint >= 65 And codePoint <= 90) Or _
           (codePoint >= 97 And codePoint <= 122) Or _
           ch = "-" Or ch = "_" Or ch = "." Or ch = "~" Then
            outText = outText & ch
        Else
            outText = outText & "%" & Right$("0" & Hex$(codePoint And &HFF), 2)
        End If
    Next i

    UrlEncodeMemory = outText
End Function
