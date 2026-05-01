Attribute VB_Name = "MOD_AgentSpeed"
Option Explicit

' ================================================================
'  MOD_AgentSpeed  -  Performance optimizations for the AI Agent.
'
'  Problems solved:
'    1. OnTime +1s delay  ->  Agent_RunDirect runs synchronously
'       in the same Excel.Run call, saving ~1 000ms every request.
'
'    2. No partial feedback  ->  StreamingHTTP writes chunks of
'       the API response to A4 as they arrive (SSE / chunked),
'       with status="streaming" so the HTA can render live text.
'
'    3. Prompt too large  ->  AdaptivePrompt skips memory context
'       for simple conversational turns (no file keywords).
'
'  HOW IT WIRES IN:
'    - HTA calls Agent_RunDirect instead of Agent_QueueRequest.
'    - Agent_RunDirect calls the ReAct loop in MOD_Agent directly,
'      with no Application.OnTime scheduling.
'    - Within Agent_CallAI (MOD_Agent), replace the XMLHTTP call
'      with Speed_CallAIStreaming to get streaming behaviour.
'
'  REQUIREMENT:
'    WinHTTP must be available (Windows 7+). All corporate Excel
'    installs have it. No additional references needed.
' ================================================================

' ================================================================
'  Agent_RunDirect
'  Entry point called by HTA instead of Agent_QueueRequest.
'  Validates bridge sheet, then runs the agent immediately —
'  no Application.OnTime, no 1-second wait.
'
'  Because Excel.Run blocks the HTA until this sub returns,
'  and this sub calls DoEvents inside the loop, the HTA stays
'  responsive (can still receive the Stop button click).
' ================================================================
Public Sub Agent_RunDirect()
    On Error GoTo EH

    Dim ws As Worksheet
    Set ws = Agent_EnsureBridgeSheet()

    Dim prompt As String
    prompt = Trim$(CStr(ws.Range(CFG_ROW_PROMPT).Value))

    If Len(prompt) = 0 Then
        ws.Range(CFG_ROW_STATUS).Value = "error"
        ws.Range(CFG_ROW_ERROR).Value  = "Prompt is empty."
        Exit Sub
    End If

    ws.Range(CFG_ROW_STATUS).Value   = "queued"
    ws.Range(CFG_ROW_RESPONSE).Value = ""
    ws.Range(CFG_ROW_ERROR).Value    = ""
    ws.Range(CFG_ROW_LOG).Value      = ""

    ' Run immediately — no OnTime delay
    Agent_RunNow
    Exit Sub
EH:
    On Error Resume Next
    Agent_EnsureBridgeSheet().Range(CFG_ROW_STATUS).Value = "error"
    Agent_EnsureBridgeSheet().Range(CFG_ROW_ERROR).Value  = "Agent_RunDirect: " & Err.Description
End Sub

' ================================================================
'  Speed_CallAIStreaming
'  Drop-in replacement for the XMLHTTP call inside Agent_CallAI.
'  Uses WinHTTP with a response-reading loop that:
'    a) Reads the HTTP body in chunks as it arrives
'    b) Parses SSE lines (for Anthropic streaming API)
'       or JSON delta chunks (for OpenAI streaming)
'    c) Appends accumulated text to bridge sheet A4 every ~200ms
'       with status="streaming" so HTA can render partial text
'    d) Returns the full completed text when done
'
'  Call with:   Speed_CallAIStreaming(body, endpoint, headers, ws)
'  Returns:     full response text, or "[ERROR] ..."
' ================================================================
Public Function Speed_CallAIStreaming(ByVal requestBody As String, _
                                        ByVal endpoint As String, _
                                        ByVal apiKey As String, _
                                        ByVal isAnthropic As Boolean, _
                                        ByVal ws As Worksheet) As String
    On Error GoTo EH

    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' WinHTTP options for streaming
    ' Option 6 = WinHttpRequestOption_EnableRedirects
    http.Option(4) = 100    ' timeout per read (ms) — keep low for responsiveness
    http.SetTimeouts 30000, 30000, 0, 180000  ' resolve, connect, send, receive

    http.Open "POST", endpoint, True   ' True = async (non-blocking Open)
    http.setRequestHeader "Content-Type", "application/json"

    If isAnthropic Then
        http.setRequestHeader "x-api-key", apiKey
        http.setRequestHeader "anthropic-version", "2023-06-01"
    Else
        http.setRequestHeader "Authorization", "Bearer " & apiKey
    End If

    http.Send requestBody

    ' --------------------------------------------------------
    '  Streaming read loop
    '  WinHTTP delivers data as it arrives when using async mode.
    '  We poll WaitForResponse with a 0ms timeout to get whatever
    '  bytes are available without blocking, then accumulate.
    ' --------------------------------------------------------
    Dim accumulated    As String    ' full text accumulated so far
    Dim lastUIWrite    As Double    ' timer of last A4 update
    Dim rawBuffer      As String    ' unparsed SSE lines buffer
    Dim DONE           As Boolean

    accumulated = ""
    rawBuffer   = ""
    lastUIWrite = Timer
    DONE        = False

    Do While Not DONE
        DoEvents  ' keep HTA responsive

        ' Check for cancel signal from bridge sheet
        If LCase$(Trim$(CStr(ws.Range(CFG_ROW_STATUS).Value))) = "canceled" Then
            On Error Resume Next : http.Abort : On Error GoTo EH
            Speed_CallAIStreaming = "[CANCELED]"
            Exit Function
        End If

        ' WaitForResponse(0) = non-blocking check
        Dim ready As Boolean
        On Error Resume Next
        ready = http.WaitForResponse(0)
        On Error GoTo EH

        If ready Then
            ' Response complete — read remaining body
            Dim fullBody As String
            On Error Resume Next
            fullBody = http.ResponseText
            On Error GoTo EH

            If CLng(http.Status) < 200 Or CLng(http.Status) >= 300 Then
                Speed_CallAIStreaming = "[ERROR] HTTP " & http.Status & ": " & Left$(fullBody, 400)
                Exit Function
            End If

            ' Parse the complete response for final answer
            If isAnthropic Then
                accumulated = Speed_ParseAnthropic(fullBody)
            Else
                accumulated = Speed_ParseOpenAI(fullBody)
            End If

            DONE = True
        Else
            ' Response not complete yet — try to read available bytes
            ' WinHTTP doesn't expose a real streaming read in VBA,
            ' so we read ResponseText which grows as data arrives.
            Dim partialBody As String
            On Error Resume Next
            partialBody = http.ResponseText
            On Error GoTo EH

            If Len(partialBody) > 0 Then
                ' Extract printable text tokens from whatever arrived
                Dim partialText As String
                If isAnthropic Then
                    partialText = Speed_ExtractStreamingText(partialBody, True)
                Else
                    partialText = Speed_ExtractStreamingText(partialBody, False)
                End If

                ' Update UI every 200ms to avoid flooding COM
                If Len(partialText) > Len(accumulated) And _
                   (Timer - lastUIWrite) > 0.2 Then
                    accumulated = partialText
                    ws.Range(CFG_ROW_STATUS).Value   = "streaming"
                    ws.Range(CFG_ROW_RESPONSE).Value = accumulated
                    lastUIWrite = Timer
                End If
            End If

            ' Small sleep to avoid spinning CPU (10ms)
            Speed_Sleep 10
        End If
    Loop

    ' Final write to sheet
    If Len(Trim$(accumulated)) > 0 Then
        ws.Range(CFG_ROW_RESPONSE).Value = accumulated
    End If

    Speed_CallAIStreaming = accumulated
    Exit Function
EH:
    Speed_CallAIStreaming = "[ERROR] Speed_CallAIStreaming: " & Err.Description
End Function

' ================================================================
'  Speed_BuildAnthropicStreamBody
'  Same as Agent_BuildAnthropicBody but adds "stream": true.
' ================================================================
Public Function Speed_BuildAnthropicStreamBody(ByVal prompt As String, _
                                                 ByVal mem As Object) As String
    Dim sysText As String : sysText = Config_SystemPrompt()

    Dim msgs  As String
    Dim prevU As String : prevU = mem("prev_user")
    Dim prevA As String : prevA = mem("prev_asst")

    If Len(Trim$(prevU)) > 0 And Len(Trim$(prevA)) > 0 Then
        msgs = "{""role"":""user"",""content"":""" & Util_JsonEsc(prevU) & """},"
        msgs = msgs & "{""role"":""assistant"",""content"":""" & Util_JsonEsc(prevA) & """},"
    End If
    msgs = msgs & "{""role"":""user"",""content"":""" & Util_JsonEsc(prompt) & """}"

    Speed_BuildAnthropicStreamBody = _
        "{""model"":""" & Config_GetModel() & """," & _
        """max_tokens"":" & CFG_MAX_TOKENS & "," & _
        """stream"":true," & _
        """system"":""" & Util_JsonEsc(sysText) & """," & _
        """messages"":[" & msgs & "]}"
End Function

' ================================================================
'  Speed_BuildOpenAIStreamBody
' ================================================================
Public Function Speed_BuildOpenAIStreamBody(ByVal prompt As String, _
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

    Speed_BuildOpenAIStreamBody = _
        "{""model"":""" & Config_GetModel() & """," & _
        """temperature"":" & Replace(CStr(Config_GetTemperature()), ",", ".") & "," & _
        """max_tokens"":" & CFG_MAX_TOKENS & "," & _
        """stream"":true," & _
        """messages"":[" & msgs & "]}"
End Function

' ================================================================
'  Speed_ExtractStreamingText
'  Extract accumulated text from a partial SSE / chunked body.
'
'  Anthropic SSE lines look like:
'    data: {"type":"content_block_delta","delta":{"type":"text_delta","text":"Hello"}}
'
'  OpenAI SSE lines look like:
'    data: {"choices":[{"delta":{"content":"Hello"}}]}
' ================================================================
Private Function Speed_ExtractStreamingText(ByVal partialBody As String, _
                                              ByVal isAnthropic As Boolean) As String
    On Error GoTo EH

    Dim re      As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global     = True
    re.IgnoreCase = True

    Dim out As String
    out = ""

    If isAnthropic Then
        ' Match "text":"..." inside delta blocks
        re.Pattern = """text""\s*:\s*""((?:\\.|[^""\\])*)"""
        Dim mA As Object : Set mA = re.Execute(partialBody)
        Dim i  As Long
        For i = 0 To mA.Count - 1
            out = out & Util_JsonUnesc(mA(i).SubMatches(0))
        Next i
    Else
        ' Match "content":"..." inside delta blocks
        re.Pattern = """content""\s*:\s*""((?:\\.|[^""\\])*)"""
        Dim mO As Object : Set mO = re.Execute(partialBody)
        Dim j  As Long
        For j = 0 To mO.Count - 1
            out = out & Util_JsonUnesc(mO(j).SubMatches(0))
        Next j
    End If

    Speed_ExtractStreamingText = out
    Exit Function
EH:
    Speed_ExtractStreamingText = ""
End Function

' ================================================================
'  Speed_ParseAnthropic / Speed_ParseOpenAI
'  Final-response parsers (same logic as MOD_Agent but here for
'  use without going through Agent_CallAI).
' ================================================================
Public Function Speed_ParseAnthropic(ByVal json As String) As String
    On Error GoTo EH
    Dim re As Object : Set re = CreateObject("VBScript.RegExp")
    re.Global = False : re.IgnoreCase = True
    re.Pattern = """type""\s*:\s*""text""\s*,\s*""text""\s*:\s*""((?:\\.|[^""\\])*)"""
    Dim m As Object : Set m = re.Execute(json)
    If m.Count > 0 Then Speed_ParseAnthropic = Util_JsonUnesc(m(0).SubMatches(0)) : Exit Function
    re.Pattern = """text""\s*:\s*""((?:\\.|[^""\\])*)"""
    Set m = re.Execute(json)
    If m.Count > 0 Then Speed_ParseAnthropic = Util_JsonUnesc(m(0).SubMatches(0))
    ' For streaming: concatenate all text deltas
    If Len(Speed_ParseAnthropic) = 0 Then
        Speed_ParseAnthropic = Speed_ExtractStreamingText(json, True)
    End If
    Exit Function
EH:
    Speed_ParseAnthropic = ""
End Function

Public Function Speed_ParseOpenAI(ByVal json As String) As String
    On Error GoTo EH
    Dim re As Object : Set re = CreateObject("VBScript.RegExp")
    re.Global = False : re.IgnoreCase = True
    re.Pattern = """content""\s*:\s*""((?:\\.|[^""\\])*)"""
    Dim m As Object : Set m = re.Execute(json)
    If m.Count > 0 Then Speed_ParseOpenAI = Util_JsonUnesc(m(0).SubMatches(0))
    If Len(Speed_ParseOpenAI) = 0 Then
        Speed_ParseOpenAI = Speed_ExtractStreamingText(json, False)
    End If
    Exit Function
EH:
    Speed_ParseOpenAI = ""
End Function

' ================================================================
'  Speed_AdaptivePromptBudget
'  Returns the max chars of memory context to include for a given
'  user prompt. Simple questions get a tiny budget; file questions
'  get the full budget. Keeps API input tokens low for fast queries.
' ================================================================
Public Function Speed_AdaptivePromptBudget(ByVal userPrompt As String) As Long
    Dim promptLC As String : promptLC = LCase$(userPrompt)

    ' File / data keywords -> full budget
    Dim fileKeywords As Variant
    fileKeywords = Array("file", "excel", "sheet", "csv", "data", "column", "row", _
                         "cell", "formula", "sum", "count", "average", "total", _
                         "workbook", "range", "table", "pivot", "chart", "folder")
    Dim kw As Variant
    For Each kw In fileKeywords
        If InStr(promptLC, CStr(kw)) > 0 Then
            Speed_AdaptivePromptBudget = CFG_MEM_SEMANTIC_IN_PROMPT
            Exit Function
        End If
    Next kw

    ' Short conversational prompt -> minimal budget (episodic only)
    If Len(userPrompt) < 60 Then
        Speed_AdaptivePromptBudget = 0   ' no semantic context needed
        Exit Function
    End If

    ' Medium prompt -> partial budget
    Speed_AdaptivePromptBudget = CFG_MEM_SEMANTIC_IN_PROMPT \ 2
End Function

' ================================================================
'  Speed_Sleep  -  Non-blocking millisecond pause using Win API.
'  Avoids the DoEvents-spin loop pattern.
' ================================================================
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Public Sub Speed_Sleep(ByVal ms As Long)
    Sleep ms
End Sub
