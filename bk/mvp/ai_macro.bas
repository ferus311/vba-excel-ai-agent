Option Explicit

Private Const BRIDGE_SHEET_NAME As String = "AI_BRIDGE"
Private Const OPENAI_ENDPOINT As String = "https://api.openai.com/v1/chat/completions"

' True  = call Add-in: Application.Run("ChatGPT", ...)
' False = call OpenAI API directly with API key
Private Const USE_ADDIN_CHATGPT As Boolean = True

' Set your API key here when USE_ADDIN_CHATGPT = False
Private Const OPENAI_API_KEY_LOCAL As String = ""

Private Const DEFAULT_MODEL As String = "gpt-4o-mini"
Private Const DEFAULT_TEMPERATURE As Double = 0.2
Private Const DEFAULT_MAX_TOKENS As Long = 1024
Private Const DEFAULT_TIMEOUT_SECONDS As Long = 60

Public Sub LaunchChatMVP_Test()
    On Error GoTo EH

    Dim htaPath As String
    htaPath = ThisWorkbook.Path & "\chatbot-ui-mvp.hta"

    If Dir$(htaPath) = "" Then
        MsgBox "HTA not found: " & htaPath, vbExclamation
        Exit Sub
    End If

    EnsureBridgeSheetMVP
    Shell "mshta.exe """ & htaPath & "?wb=" & UrlEncodeMVP(ThisWorkbook.FullName) & """", vbNormalFocus
    Exit Sub

EH:
    MsgBox "LaunchChatMVP_Test error: " & Err.Description, vbCritical
End Sub

Public Sub AI_ProcessBridgeRequest_MVP()
    On Error GoTo EH

    Dim ws As Worksheet
    Set ws = EnsureBridgeSheetMVP()

    Dim reqId As String
    Dim prompt As String
    reqId = Trim$(CStr(ws.Range("A1").Value))
    prompt = Trim$(CStr(ws.Range("A2").Value))

    ws.Range("A3").Value = "pending"
    ws.Range("A4").Value = ""
    ws.Range("A5").Value = ""

    If Len(prompt) = 0 Then
        ws.Range("A3").Value = "error"
        ws.Range("A5").Value = "Prompt is empty."
        Exit Sub
    End If

    Dim resultText As String
    If USE_ADDIN_CHATGPT Then
        resultText = CallChatGPTAddinMVP(prompt)
    Else
        resultText = CallOpenAIApiMVP(prompt)
    End If

    ws.Range("A1").Value = reqId
    ws.Range("A3").Value = "done"
    ws.Range("A4").Value = resultText
    ws.Range("A5").Value = ""
    Exit Sub

EH:
    ws.Range("A3").Value = "error"
    ws.Range("A5").Value = Err.Description
End Sub

Private Function CallChatGPTAddinMVP(ByVal prompt As String) As String
    Dim v As Variant
    Dim e1 As String
    Dim e2 As String

    On Error Resume Next
    v = Application.Run("ChatGPT", prompt, , DEFAULT_TEMPERATURE, DEFAULT_MAX_TOKENS, DEFAULT_TIMEOUT_SECONDS, DEFAULT_MODEL)
    If Err.Number <> 0 Then
        e1 = Err.Description
        Err.Clear
        v = Application.Run("ChatGPT", prompt, , DEFAULT_TEMPERATURE, DEFAULT_MAX_TOKENS, DEFAULT_TIMEOUT_SECONDS)
    End If

    If Err.Number <> 0 Then
        e2 = Err.Description
        Err.Clear
        v = Application.Run("ChatGPT", prompt)
    End If

    If Err.Number <> 0 Then
        Dim e3 As String
        e3 = Err.Description
        Err.Clear
        On Error GoTo 0
        Err.Raise vbObjectError + 3100, "CallChatGPTAddinMVP", _
                  "ChatGPT call failed: " & e3 & _
                  " | model sig: " & e1 & _
                  " | no-model sig: " & e2
    End If
    On Error GoTo 0

    CallChatGPTAddinMVP = VariantToStringMVP(v)

    If Len(Trim$(CallChatGPTAddinMVP)) = 0 Then
        Err.Raise vbObjectError + 3101, "CallChatGPTAddinMVP", "ChatGPT returned empty response."
    End If
End Function

Private Function CallOpenAIApiMVP(ByVal prompt As String) As String
    Dim apiKey As String
    apiKey = GetApiKeyMVP()

    If Len(apiKey) = 0 Then
        Err.Raise vbObjectError + 3200, "CallOpenAIApiMVP", _
                  "Missing OPENAI_API_KEY. Set OPENAI_API_KEY_LOCAL or environment variable OPENAI_API_KEY."
    End If

    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")

    Dim body As String
    body = BuildOpenAIRequestBodyMVP(prompt)

    http.Open "POST", OPENAI_ENDPOINT, False
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "Authorization", "Bearer " & apiKey
    http.send body

    If CLng(http.Status) < 200 Or CLng(http.Status) >= 300 Then
        Err.Raise vbObjectError + 3201, "CallOpenAIApiMVP", _
                  "OpenAI API HTTP error " & CStr(http.Status) & ": " & Left$(CStr(http.responseText), 500)
    End If

    CallOpenAIApiMVP = ParseAssistantMessageMVP(CStr(http.responseText))
    If Len(Trim$(CallOpenAIApiMVP)) = 0 Then
        Err.Raise vbObjectError + 3202, "CallOpenAIApiMVP", "Unable to parse assistant content from API response."
    End If
End Function

Private Function GetApiKeyMVP() As String
    If Len(Trim$(OPENAI_API_KEY_LOCAL)) > 0 Then
        GetApiKeyMVP = Trim$(OPENAI_API_KEY_LOCAL)
        Exit Function
    End If

    GetApiKeyMVP = Trim$(Environ$("OPENAI_API_KEY"))
End Function

Private Function BuildOpenAIRequestBodyMVP(ByVal prompt As String) As String
    BuildOpenAIRequestBodyMVP = "{""model"": """ & DEFAULT_MODEL & """, " & _
                              """messages"": [{""role"": ""user"", ""content"": """ & JsonEscapeMVP(prompt) & """}], " & _
                              """temperature"": " & Replace(CStr(DEFAULT_TEMPERATURE), ",", ".") & ", " & _
                              """max_tokens"": " & CStr(DEFAULT_MAX_TOKENS) & "}"
End Function

Private Function ParseAssistantMessageMVP(ByVal jsonText As String) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")

    re.Global = False
    re.IgnoreCase = True
    re.MultiLine = True
    re.Pattern = """content""\s*:\s*""((?:\\.|[^""\\])*)"""

    Dim matches As Object
    Set matches = re.Execute(jsonText)

    If matches.Count = 0 Then
        ParseAssistantMessageMVP = ""
        Exit Function
    End If

    ParseAssistantMessageMVP = JsonUnescapeMVP(matches(0).SubMatches(0))
End Function

Private Function JsonEscapeMVP(ByVal s As String) As String
    Dim t As String
    t = s
    t = Replace(t, "\", "\\")
    t = Replace(t, Chr$(34), Chr$(92) & Chr$(34))
    t = Replace(t, vbCrLf, "\n")
    t = Replace(t, vbCr, "\n")
    t = Replace(t, vbLf, "\n")
    JsonEscapeMVP = t
End Function

Private Function JsonUnescapeMVP(ByVal s As String) As String
    Dim t As String
    t = s
    t = Replace(t, "\n", vbCrLf)
    t = Replace(t, "\r", vbCr)
    t = Replace(t, "\t", vbTab)
    t = Replace(t, Chr$(92) & Chr$(34), Chr$(34))
    t = Replace(t, "\\", Chr$(92))
    JsonUnescapeMVP = t
End Function

Private Function VariantToStringMVP(ByVal v As Variant) As String
    If IsError(v) Then
        VariantToStringMVP = "#Error"
    ElseIf IsNull(v) Then
        VariantToStringMVP = ""
    ElseIf IsEmpty(v) Then
        VariantToStringMVP = ""
    Else
        VariantToStringMVP = CStr(v)
    End If
End Function

Private Function EnsureBridgeSheetMVP() As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BRIDGE_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = BRIDGE_SHEET_NAME
    End If

    Set EnsureBridgeSheetMVP = ws
End Function

Private Function UrlEncodeMVP(ByVal s As String) As String
    Dim i As Long, ch As String, cp As Long, outText As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        cp = AscW(ch)

        If (cp >= 48 And cp <= 57) Or _
           (cp >= 65 And cp <= 90) Or _
           (cp >= 97 And cp <= 122) Or _
           ch = "-" Or ch = "_" Or ch = "." Or ch = "~" Then
            outText = outText & ch
        Else
            outText = outText & "%" & Right$("0" & Hex$(cp And &HFF), 2)
        End If
    Next i

    UrlEncodeMVP = outText
End Function
