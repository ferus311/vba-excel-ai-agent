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

Private Const BRIDGE_SHEET_NAME As String = "AI_BRIDGE"
Private Const OPENAI_ENDPOINT As String = "https://api.openai.com/v1/chat/completions"
Private Const OPENAI_API_KEY_LOCAL As String = "" ' Set your API key here if needed.
Private Const DEFAULT_SYSTEM_PROMPT As String = "You are a helpful Excel assistant. Keep answers concise and practical."
Private Const DEFAULT_MODEL As String = "gpt-4o-mini"
Private Const DEFAULT_TEMPERATURE As Double = 0.2
Private Const DEFAULT_MAX_TOKENS As Long = 4096
Private Const DEFAULT_TIMEOUT_SECONDS As Long = 120
Private Const MAX_MEMORY_CHARS As Long = 3000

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
    prevU = Trim$(CStr(ws.Range("B6").Value))
    prevA = Trim$(CStr(ws.Range("B7").Value))

    Dim response As String
    If USE_ADDIN_CHATGPT Then
        response = CallChatGPTWithMemory(prompt, prevU, prevA)
    Else
        response = CallOpenAIWithMemoryAPI(prompt, prevU, prevA)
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
    ws.Range("B6").Value = TrimToMax(prompt, MAX_MEMORY_CHARS)
    ws.Range("B7").Value = TrimToMax(response, MAX_MEMORY_CHARS)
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
    ws.Range("A5").Value = "Memory cleared."
End Sub

Private Function CallChatGPTWithMemory(ByVal fullPrompt As String, ByVal prevU As String, ByVal prevA As String) As String
    Dim modelName As String
    Dim temperature As Double
    Dim composedPrompt As String
    Dim firstErr As String
    Dim secondErr As String

    modelName = GetModelNameMemory()
    temperature = GetTemperatureMemory()
    composedPrompt = BuildPromptWithRollingMemory(fullPrompt, prevU, prevA)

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

Private Function BuildPromptWithRollingMemory(ByVal fullPrompt As String, ByVal prevU As String, ByVal prevA As String) As String
    Dim parts As String
    parts = ""

    If Len(Trim$(prevU)) > 0 Then
        parts = parts & "Previous user message:" & vbCrLf & TrimToMax(prevU, MAX_MEMORY_CHARS) & vbCrLf & vbCrLf
    End If

    If Len(Trim$(prevA)) > 0 Then
        parts = parts & "Previous assistant message:" & vbCrLf & TrimToMax(prevA, MAX_MEMORY_CHARS) & vbCrLf & vbCrLf
    End If

    BuildPromptWithRollingMemory = parts & "Current user request:" & vbCrLf & fullPrompt
End Function

Private Function CallOpenAIWithMemoryAPI(ByVal fullPrompt As String, ByVal prevU As String, ByVal prevA As String) As String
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
    requestBody = BuildOpenAIRequestBody(fullPrompt, prevU, prevA, modelName, temperature)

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
                                        ByVal modelName As String, ByVal temperature As Double) As String
    Dim messagesJson As String
    messagesJson = "{""role"": ""system"", ""content"": """ & JsonEscapeMemory(DEFAULT_SYSTEM_PROMPT) & """}"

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

    If Len(Trim$(CStr(ws.Range("B3").Value))) = 0 Then
        ws.Range("B3").Value = DEFAULT_MODEL
    End If

    If Len(Trim$(CStr(ws.Range("B4").Value))) = 0 Then
        ws.Range("B4").Value = CStr(DEFAULT_TEMPERATURE)
    End If

    Set EnsureBridgeSheetMemory = ws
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
