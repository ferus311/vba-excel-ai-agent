Attribute VB_Name = "MOD_Agent"
Option Explicit

' ================================================================
'  MOD_Agent  -  Excel AI Agent: ReAct loop with 3-tier memory.
'
'  Flow per user request:
'    1. HTA writes prompt to A2, calls Agent_QueueRequest
'    2. Agent_QueueRequest schedules Agent_RunNow (+1s)
'    3. Agent_RunNow:
'         a. Load all memory tiers from bridge sheet (MOD_Memory)
'         b. Build prompt context: self-awareness + episodic + semantic
'         c. Run ReAct loop (Thought -> Action -> Observation)
'            - Pass live `mem` object to Tool_Dispatch so file loads
'              auto-register into semantic memory
'         d. On completion: update all memory tiers, persist to sheet
'    4. HTA polls signal file or bridge sheet for "done" status
' ================================================================

' ----------------------------------------------------------------
'  Agent_EnsureBridgeSheet
' ----------------------------------------------------------------
Public Function Agent_EnsureBridgeSheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(CFG_BRIDGE_SHEET)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add( _
            After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name    = CFG_BRIDGE_SHEET
        ws.Visible = xlSheetVeryHidden

        ws.Range("C1").Value  = "[A1] req_id"
        ws.Range("C2").Value  = "[A2] user_prompt"
        ws.Range("C3").Value  = "[A3] status"
        ws.Range("C4").Value  = "[A4] ai_response"
        ws.Range("C5").Value  = "[A5] error_msg"
        ws.Range("C6").Value  = "[A6] agent_log (scratchpad)"
        ws.Range("D2").Value  = "[B2] api_key  <- paste key here or set env var"
        ws.Range("D3").Value  = "[B3] model    <- overrides CFG_MODEL"
        ws.Range("D4").Value  = "[B4] temperature"
        ws.Range("D6").Value  = "[B6] prev_user"
        ws.Range("D7").Value  = "[B7] prev_assistant"
        ws.Range("D8").Value  = "[B8] signal_file_path"
        ws.Range("D9").Value  = "[B9] EPISODIC MEMORY  (conversation turns)"
        ws.Range("D10").Value = "[B10] SEMANTIC MEMORY (file snapshots + facts)"
        ws.Range("D11").Value = "[B11] FILE REGISTRY   (loaded files index)"
        ws.Range("D12").Value = "[B12] CONTEXT FLAGS   (last_file etc.)"

        ws.Range("B3").Value = CFG_MODEL
        ws.Range("B4").Value = CFG_TEMPERATURE
        ws.Columns("A:B").ColumnWidth = 90
    End If

    Set Agent_EnsureBridgeSheet = ws
End Function

' ----------------------------------------------------------------
'  Agent_QueueRequest  -  legacy entry point (kept for compatibility)
'  HTA now calls Agent_RunDirect (MOD_AgentSpeed) which skips the
'  OnTime delay. This sub is kept so old macro buttons still work.
' ----------------------------------------------------------------
Public Sub Agent_QueueRequest()
    On Error GoTo EH
    Dim ws As Worksheet : Set ws = Agent_EnsureBridgeSheet()

    If Len(Trim$(CStr(ws.Range(CFG_ROW_PROMPT).Value))) = 0 Then
        ws.Range(CFG_ROW_STATUS).Value = "error"
        ws.Range(CFG_ROW_ERROR).Value  = "Prompt is empty."
        Exit Sub
    End If

    ws.Range(CFG_ROW_STATUS).Value   = "queued"
    ws.Range(CFG_ROW_RESPONSE).Value = ""
    ws.Range(CFG_ROW_ERROR).Value    = ""
    ws.Range(CFG_ROW_LOG).Value      = ""

    ' Use OnTime only as fallback — HTA prefers Agent_RunDirect
    Application.OnTime Now + TimeValue("00:00:01"), "Agent_RunNow"
    Exit Sub
EH:
    On Error Resume Next
    Agent_EnsureBridgeSheet().Range(CFG_ROW_STATUS).Value = "error"
    Agent_EnsureBridgeSheet().Range(CFG_ROW_ERROR).Value  = "Agent_QueueRequest: " & Err.Description
End Sub

' ----------------------------------------------------------------
'  Agent_RunNow  -  Main ReAct loop (triggered by OnTime)
' ----------------------------------------------------------------
Public Sub Agent_RunNow()
    On Error GoTo EH

    Dim ws As Worksheet : Set ws = Agent_EnsureBridgeSheet()

    Dim reqId  As String : reqId  = Trim$(CStr(ws.Range(CFG_ROW_REQID).Value))
    Dim prompt As String : prompt = Trim$(CStr(ws.Range(CFG_ROW_PROMPT).Value))

    If Len(prompt) = 0 Then
        Agent_WriteStatus ws, "error", "", "Prompt is empty."
        Exit Sub
    End If
    If LCase$(CStr(ws.Range(CFG_ROW_STATUS).Value)) = "canceled" Then
        Agent_WriteStatus ws, "canceled", "", ""
        Exit Sub
    End If

    ws.Range(CFG_ROW_STATUS).Value = "thinking"

    ' ============================================================
    '  STEP 1: Load all memory tiers
    ' ============================================================
    Dim mem As Object
    Set mem = Mem_LoadAll(ws)

    ' ============================================================
    '  STEP 2: Build memory context for this prompt
    '  This is the key optimization: simple prompts get minimal
    '  context; file questions get relevant semantic blocks.
    ' ============================================================
    Dim memContext    As String
    Dim selfAwareness As String
    memContext    = Mem_BuildPromptContext(mem, prompt)
    selfAwareness = Mem_BuildSelfAwarenessNote(mem)

    Dim basePrompt As String
    basePrompt = Util_Limit(prompt, CFG_MAX_PROMPT_IN)

    ' ============================================================
    '  STEP 3: ReAct loop
    ' ============================================================
    Dim agentLog    As String
    Dim loopPrompt  As String
    Dim aiReply     As String
    Dim finalAnswer As String
    Dim actionXml   As String
    Dim observation As String
    Dim step        As Long
    Dim startTime   As Double

    agentLog    = ""
    step        = 0
    startTime   = Timer
    finalAnswer = ""

    ' First loop prompt includes self-awareness + memory context
    loopPrompt = Agent_BuildFirstPrompt(basePrompt, selfAwareness, memContext)

    Do
        ' Safety guards -------------------------------------------
        If Timer - startTime > CFG_AGENT_TIMEOUT_S Then
            finalAnswer = "[TIMEOUT] Agent exceeded " & CFG_AGENT_TIMEOUT_S & "s."
            Exit Do
        End If
        If LCase$(CStr(ws.Range(CFG_ROW_STATUS).Value)) = "canceled" Then
            finalAnswer = "[CANCELED]"
            Exit Do
        End If

        step = step + 1
        ws.Range(CFG_ROW_STATUS).Value = "step " & step & " / " & CFG_MAX_STEPS

        ' Call AI -------------------------------------------------
        aiReply = Agent_CallAI(loopPrompt, mem, agentLog)

        If Left$(aiReply, 7) = "[ERROR]" Then
            finalAnswer = aiReply
            Exit Do
        End If

        agentLog = agentLog & "=== Step " & step & " ===" & vbCrLf & aiReply & vbCrLf & vbCrLf
        ws.Range(CFG_ROW_LOG).Value = Util_Limit(agentLog, 30000)
        DoEvents

        ' Check for action tag ------------------------------------
        actionXml = Agent_ExtractActionTag(aiReply)

        If Len(actionXml) = 0 Then
            ' No action -> AI has final answer
            finalAnswer = aiReply
            Exit Do
        End If

        If step >= CFG_MAX_STEPS Then
            finalAnswer = aiReply & vbCrLf & vbCrLf & _
                "[Max steps (" & CFG_MAX_STEPS & ") reached. Stopping.]"
            Exit Do
        End If

        ' Execute tool  (pass mem so load_file can register) ------
        ws.Range(CFG_ROW_STATUS).Value = "executing tool (step " & step & ")"
        observation = Tool_Dispatch(actionXml, mem)

        agentLog = agentLog & _
            "<observation>" & vbCrLf & observation & vbCrLf & "</observation>" & vbCrLf & vbCrLf

        ' Rebuild loop prompt with scratchpad (no re-adding full memContext)
        ' Keeps subsequent steps lean: memory context already seen by AI
        loopPrompt = Agent_BuildContinuePrompt(basePrompt, agentLog, memContext)
    Loop

    ' Check cancel
    If LCase$(CStr(ws.Range(CFG_ROW_STATUS).Value)) = "canceled" Then
        Agent_WriteStatus ws, "canceled", "", ""
        Exit Sub
    End If

    ' ============================================================
    '  STEP 4: Persist results + update memory
    ' ============================================================
    Agent_WriteStatus ws, "done", finalAnswer, ""
    Agent_WriteSignal ws, reqId, "done", finalAnswer

    ' Update memory tiers
    Mem_AfterRequest mem, prompt, finalAnswer, agentLog
    Mem_SaveAll ws, mem

    Exit Sub
EH:
    On Error Resume Next
    Dim wsE As Worksheet : Set wsE = Agent_EnsureBridgeSheet()
    wsE.Range(CFG_ROW_STATUS).Value = "error"
    wsE.Range(CFG_ROW_ERROR).Value  = "Agent_RunNow: " & Err.Description
    Agent_WriteSignal wsE, Trim$(CStr(wsE.Range(CFG_ROW_REQID).Value)), "error", Err.Description
End Sub

' ----------------------------------------------------------------
'  Agent_Cancel
' ----------------------------------------------------------------
Public Sub Agent_Cancel()
    On Error Resume Next
    Agent_EnsureBridgeSheet().Range(CFG_ROW_STATUS).Value = "canceled"
End Sub

' ----------------------------------------------------------------
'  Agent_ClearMemory  -  Full wipe of all memory tiers
' ----------------------------------------------------------------
Public Sub Agent_ClearMemory()
    Dim ws As Worksheet : Set ws = Agent_EnsureBridgeSheet()
    ws.Range(CFG_ROW_PREV_USER).Value = ""
    ws.Range(CFG_ROW_PREV_ASST).Value = ""
    ws.Range(CFG_ROW_EPISODIC).Value  = ""
    ws.Range(CFG_ROW_SEMANTIC).Value  = ""
    ws.Range(CFG_ROW_FILE_REG).Value  = ""
    ws.Range(CFG_ROW_CTX_FLAGS).Value = ""
    ws.Range(CFG_ROW_ERROR).Value     = "All memory cleared: " & Now
    ws.Range(CFG_ROW_LOG).Value       = ""
    MsgBox "All memory tiers cleared.", vbInformation, "Excel AI Agent"
End Sub

' ----------------------------------------------------------------
'  Agent_ClearFileMemory  -  Clear only file snapshots (keep conversation)
' ----------------------------------------------------------------
Public Sub Agent_ClearFileMemory()
    Dim ws As Worksheet : Set ws = Agent_EnsureBridgeSheet()
    ws.Range(CFG_ROW_SEMANTIC).Value  = ""
    ws.Range(CFG_ROW_FILE_REG).Value  = ""
    ws.Range(CFG_ROW_CTX_FLAGS).Value = ""
    MsgBox "File memory cleared. Conversation history retained.", vbInformation, "Excel AI Agent"
End Sub

' ================================================================
'  Prompt builders
' ================================================================
Private Function Agent_BuildFirstPrompt(ByVal userPrompt As String, _
                                         ByVal selfAwareness As String, _
                                         ByVal memContext As String) As String
    ' Use adaptive budget: simple prompts skip heavy semantic context.
    ' Speed_AdaptivePromptBudget returns 0 for casual questions,
    ' full budget for file/data questions.
    Dim budget As Long
    budget = Speed_AdaptivePromptBudget(userPrompt)

    Dim out As String
    ' Self-awareness note always included (tiny, critical)
    If Len(Trim$(selfAwareness)) > 0 Then
        out = selfAwareness & vbCrLf & vbCrLf
    End If
    ' Memory context only if budget allows
    If budget > 0 And Len(Trim$(memContext)) > 0 Then
        out = out & Util_Limit(memContext, budget) & vbCrLf & vbCrLf
    End If
    out = out & "USER REQUEST:" & vbCrLf & userPrompt
    Agent_BuildFirstPrompt = Util_Limit(out, CFG_PROMPT_BUDGET)
End Function

Private Function Agent_BuildContinuePrompt(ByVal userPrompt As String, _
                                             ByVal agentLog As String, _
                                             ByVal memContext As String) As String
    ' Subsequent calls: user prompt + scratchpad only
    ' memContext omitted (AI has already seen it in the same context window)
    Dim out As String
    out = "USER REQUEST:" & vbCrLf & userPrompt & vbCrLf & vbCrLf & _
          "=== Steps so far ===" & vbCrLf & _
          Util_Limit(agentLog, 10000) & vbCrLf & _
          "=== Continue from the last <observation> ==="
    Agent_BuildContinuePrompt = Util_Limit(out, CFG_PROMPT_BUDGET)
End Function

' ================================================================
'  Agent_CallAI  -  Route to Add-in or Streaming REST API
'  Delegates HTTP to Speed_CallAIStreaming (MOD_AgentSpeed).
'  That function writes partial text to A4 every ~200ms so the
'  HTA can render live text while the AI is still generating.
' ================================================================
Private Function Agent_CallAI(ByVal prompt As String, _
                               ByVal mem As Object, _
                               ByVal scratchpad As String) As String
    On Error GoTo EH

    Dim ws As Worksheet : Set ws = Agent_EnsureBridgeSheet()

    If CFG_USE_ADDIN Then
        Dim plainPrompt As String
        plainPrompt = Config_SystemPrompt() & vbCrLf & vbCrLf & prompt
        Dim addinRes As String
        On Error Resume Next
        addinRes = CStr(Application.Run("ChatGPT", plainPrompt, , CFG_TEMPERATURE, _
                                         CFG_MAX_TOKENS, CFG_TIMEOUT, Config_GetModel()))
        If Err.Number <> 0 Then Err.Clear : addinRes = CStr(Application.Run("ChatGPT", plainPrompt))
        On Error GoTo EH
        Agent_CallAI = IIf(Len(Trim$(addinRes)) = 0, "[ERROR] Add-in returned empty.", addinRes)
        Exit Function
    End If

    Dim apiKey As String : apiKey = Config_GetApiKey()
    If Len(apiKey) = 0 Then
        Agent_CallAI = "[ERROR] No API key found." & vbCrLf & _
            "Fix: (A) paste key in AI_BRIDGE!B2  " & _
            "(B) set env var ANTHROPIC_API_KEY  " & _
            "(C) set CFG_API_KEY_INLINE in MOD_Config"
        Exit Function
    End If

    Dim isAnthropic As Boolean
    isAnthropic = (InStr(1, LCase$(CFG_ENDPOINT), "anthropic", vbTextCompare) > 0)

    ' Build streaming body (adds "stream":true)
    Dim body As String
    If isAnthropic Then
        body = Speed_BuildAnthropicStreamBody(prompt, mem)
    Else
        body = Speed_BuildOpenAIStreamBody(prompt, mem)
    End If

    ' Call streaming HTTP — writes partials to A4 during generation
    Dim result As String
    result = Speed_CallAIStreaming(body, CFG_ENDPOINT, apiKey, isAnthropic, ws)

    Agent_CallAI = IIf(Len(Trim$(result)) = 0, "[ERROR] Empty API response.", result)
    Exit Function
EH:
    Agent_CallAI = "[ERROR] Agent_CallAI: " & Err.Description
End Function

' ================================================================
'  Request body builders
'  Note: memory context is already IN the prompt string.
'  These just wrap it in the correct API format.
' ================================================================
Private Function Agent_BuildAnthropicBody(ByVal prompt As String, _
                                           ByVal mem As Object) As String
    Dim sysText As String : sysText = Config_SystemPrompt()

    ' Only add prev turn if it exists (for conversational context in API)
    Dim msgs As String
    Dim prevU As String : prevU = mem("prev_user")
    Dim prevA As String : prevA = mem("prev_asst")

    If Len(Trim$(prevU)) > 0 And Len(Trim$(prevA)) > 0 Then
        msgs = "{""role"":""user"",""content"":""" & Util_JsonEsc(prevU) & """},"
        msgs = msgs & "{""role"":""assistant"",""content"":""" & Util_JsonEsc(prevA) & """},"
    End If

    msgs = msgs & "{""role"":""user"",""content"":""" & Util_JsonEsc(prompt) & """}"

    Agent_BuildAnthropicBody = _
        "{""model"":""" & Config_GetModel() & """," & _
        """max_tokens"":" & CFG_MAX_TOKENS & "," & _
        """system"":""" & Util_JsonEsc(sysText) & """," & _
        """messages"":[" & msgs & "]}"
End Function

Private Function Agent_BuildOpenAIBody(ByVal prompt As String, _
                                        ByVal mem As Object) As String
    Dim sysText As String : sysText = Config_SystemPrompt()
    Dim msgs    As String
    msgs = "{""role"":""system"",""content"":""" & Util_JsonEsc(sysText) & """},"

    Dim prevU As String : prevU = mem("prev_user")
    Dim prevA As String : prevA = mem("prev_asst")
    If Len(Trim$(prevU)) > 0 And Len(Trim$(prevA)) > 0 Then
        msgs = msgs & "{""role"":""user"",""content"":""" & Util_JsonEsc(prevU) & """},"
        msgs = msgs & "{""role"":""assistant"",""content"":""" & Util_JsonEsc(prevA) & """},"
    End If

    msgs = msgs & "{""role"":""user"",""content"":""" & Util_JsonEsc(prompt) & """}"

    Agent_BuildOpenAIBody = _
        "{""model"":""" & Config_GetModel() & """," & _
        """temperature"":" & Replace(CStr(Config_GetTemperature()), ",", ".") & "," & _
        """max_tokens"":" & CFG_MAX_TOKENS & "," & _
        """messages"":[" & msgs & "]}"
End Function

' ================================================================
'  Response parsers
' ================================================================
Private Function Agent_ParseAnthropic(ByVal json As String) As String
    On Error GoTo EH
    Dim re As Object : Set re = CreateObject("VBScript.RegExp")
    re.Global = False : re.IgnoreCase = True
    re.Pattern = """type""\s*:\s*""text""\s*,\s*""text""\s*:\s*""((?:\\.|[^""\\])*)"""
    Dim m As Object : Set m = re.Execute(json)
    If m.Count > 0 Then Agent_ParseAnthropic = Util_JsonUnesc(m(0).SubMatches(0)) : Exit Function
    re.Pattern = """text""\s*:\s*""((?:\\.|[^""\\])*)"""
    Set m = re.Execute(json)
    If m.Count > 0 Then Agent_ParseAnthropic = Util_JsonUnesc(m(0).SubMatches(0))
    Exit Function
EH:
    Agent_ParseAnthropic = ""
End Function

Private Function Agent_ParseOpenAI(ByVal json As String) As String
    On Error GoTo EH
    Dim re As Object : Set re = CreateObject("VBScript.RegExp")
    re.Global = False : re.IgnoreCase = True
    re.Pattern = """content""\s*:\s*""((?:\\.|[^""\\])*)"""
    Dim m As Object : Set m = re.Execute(json)
    If m.Count > 0 Then Agent_ParseOpenAI = Util_JsonUnesc(m(0).SubMatches(0))
    Exit Function
EH:
    Agent_ParseOpenAI = ""
End Function

' ================================================================
'  ExtractActionTag
' ================================================================
Private Function Agent_ExtractActionTag(ByVal txt As String) As String
    On Error GoTo EH
    Dim re As Object : Set re = CreateObject("VBScript.RegExp")
    re.Global = False : re.IgnoreCase = True : re.MultiLine = True
    re.Pattern = "<action\s[^>]*/?>(?:</action>)?"
    Dim m As Object : Set m = re.Execute(txt)
    If m.Count > 0 Then Agent_ExtractActionTag = Trim$(m(0).Value)
    Exit Function
EH:
    Agent_ExtractActionTag = ""
End Function

' ================================================================
'  Bridge sheet helpers
' ================================================================
Private Sub Agent_WriteStatus(ByVal ws As Worksheet, _
                               ByVal status As String, _
                               ByVal response As String, _
                               ByVal errMsg As String)
    On Error Resume Next
    ws.Range(CFG_ROW_STATUS).Value   = status
    ws.Range(CFG_ROW_RESPONSE).Value = response
    ws.Range(CFG_ROW_ERROR).Value    = errMsg
End Sub

Private Sub Agent_WriteSignal(ByVal ws As Worksheet, _
                               ByVal reqId As String, _
                               ByVal status As String, _
                               ByVal msg As String)
    On Error Resume Next
    Dim signalPath As String : signalPath = Trim$(CStr(ws.Range(CFG_ROW_SIGNAL).Value))
    If Len(signalPath) = 0 Then Exit Sub

    Dim payload As String
    payload = "reqId=" & reqId & vbCrLf & _
              "status=" & status & vbCrLf & _
              "message=" & Replace(Replace(msg, vbCrLf, "\n"), vbCr, "\n")

    Agent_WriteUtf8File signalPath, payload
End Sub

Private Sub Agent_WriteUtf8File(ByVal filePath As String, ByVal content As String)
    On Error GoTo Fallback
    Dim stm As Object : Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2 : stm.Charset = "utf-8" : stm.Open
    stm.WriteText content
    stm.SaveToFile filePath, 2
    stm.Close
    Exit Sub
Fallback:
    On Error Resume Next
    Dim ff As Integer : ff = FreeFile
    Open filePath For Output As #ff
    Print #ff, content
    Close #ff
End Sub
