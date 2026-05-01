Attribute VB_Name = "MOD_Memory"
Option Explicit

' ================================================================
'  MOD_Memory  -  3-Tier Memory System for the Excel AI Agent
'
'  TIER 1: Working Memory
'    - Current agent loop scratchpad (observations, steps)
'    - Lives only during one request, never persisted
'    - Trimmed before being fed into prompt
'
'  TIER 2: Episodic Memory  (bridge sheet B9)
'    - Recent conversation turns (user + assistant summary pairs)
'    - ALWAYS included in every prompt but in compact form
'    - Auto-compresses old turns when limit exceeded
'    - Format: JSON-like array of {u:"...",a:"..."} records
'
'  TIER 3: Semantic Memory  (bridge sheet B10 + B11)
'    - B10: distilled facts + file summaries (key insights)
'    - B11: file registry (path -> snapshot index mapping)
'    - Loaded SELECTIVELY per request based on keyword relevance
'    - File content snapshots stored as named blocks
'
'  File Registry  (bridge sheet B11)
'    - Tracks every file that has been loaded this session
'    - Format: path|sheet|timestamp|snapshot_key
'    - Used for self-awareness: "do I already know this file?"
'
'  Context Flags  (bridge sheet B12)
'    - Lightweight key=value state for self-awareness checks
'    - last_file, last_sheet, loaded_files list
' ================================================================

' ================================================================
'  Mem_LoadAll
'  Load all memory tiers from bridge sheet into a MemState struct.
'  Returns a Type-like object encoded as a pipe-delimited string.
'  (VBA doesn't support returning custom Types from functions easily,
'   so we use a simple wrapper object Dictionary.)
' ================================================================
Public Function Mem_LoadAll(ByVal ws As Worksheet) As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")

    d("episodic")    = SafeRead(ws, CFG_ROW_EPISODIC)
    d("semantic")    = SafeRead(ws, CFG_ROW_SEMANTIC)
    d("file_reg")    = SafeRead(ws, CFG_ROW_FILE_REG)
    d("ctx_flags")   = SafeRead(ws, CFG_ROW_CTX_FLAGS)
    d("prev_user")   = SafeRead(ws, CFG_ROW_PREV_USER)
    d("prev_asst")   = SafeRead(ws, CFG_ROW_PREV_ASST)

    Set Mem_LoadAll = d
End Function

' ================================================================
'  Mem_SaveAll
'  Persist all memory tiers back to bridge sheet.
' ================================================================
Public Sub Mem_SaveAll(ByVal ws As Worksheet, ByVal mem As Object)
    On Error Resume Next
    ws.Range(CFG_ROW_EPISODIC).Value  = mem("episodic")
    ws.Range(CFG_ROW_SEMANTIC).Value  = mem("semantic")
    ws.Range(CFG_ROW_FILE_REG).Value  = mem("file_reg")
    ws.Range(CFG_ROW_CTX_FLAGS).Value = mem("ctx_flags")
    ws.Range(CFG_ROW_PREV_USER).Value = mem("prev_user")
    ws.Range(CFG_ROW_PREV_ASST).Value = mem("prev_asst")
End Sub

' ================================================================
'  Mem_BuildPromptContext
'  Assemble the memory context block injected into each request.
'  This is the core of prompt optimization:
'    - Simple prompts  -> include ONLY episodic (small)
'    - File questions  -> also include relevant semantic blocks
'    - Full budget     -> never exceeded
'
'  Returns a string to append to the system prompt.
' ================================================================
Public Function Mem_BuildPromptContext(ByVal mem As Object, _
                                        ByVal userPrompt As String) As String
    Dim out     As String
    Dim budget  As Long
    Dim NL      As String
    NL     = vbCrLf
    budget = CFG_PROMPT_BUDGET
    out    = ""

    ' --- Episodic: ALWAYS included (compact) ---------------------
    Dim ep As String
    ep = Mem_GetEpisodicCompact(mem("episodic"), CFG_MEM_EPISODIC_IN_PROMPT)
    If Len(ep) > 0 Then
        out = out & "[CONVERSATION HISTORY]" & NL & ep & NL & NL
        budget = budget - Len(ep)
    End If

    ' --- File registry: always show (tiny, critical for awareness)
    Dim reg As String
    reg = Mem_FormatFileRegistry(mem("file_reg"))
    If Len(reg) > 0 Then
        out = out & "[LOADED FILES]" & NL & reg & NL & NL
        budget = budget - Len(reg)
    End If

    ' --- Semantic: load only if prompt references files/data -----
    If budget > 500 Then
        Dim relevantSemantic As String
        relevantSemantic = Mem_GetRelevantSemantic( _
            mem("semantic"), mem("file_reg"), userPrompt, _
            WorksheetFunction.Min(budget - 500, CFG_MEM_SEMANTIC_IN_PROMPT))
        If Len(relevantSemantic) > 0 Then
            out = out & "[FILE CONTEXT]" & NL & relevantSemantic & NL & NL
        End If
    End If

    Mem_BuildPromptContext = Trim$(out)
End Function

' ================================================================
'  Mem_AfterRequest
'  Call after every completed request to update all memory tiers.
'  userPrompt, aiResponse -> new episodic turn
'  fileSnapshots -> new semantic blocks (from tool observations)
' ================================================================
Public Sub Mem_AfterRequest(ByVal mem As Object, _
                              ByVal userPrompt As String, _
                              ByVal aiResponse As String, _
                              ByVal agentLog As String)
    ' Update episodic memory
    mem("prev_user") = Util_Limit(userPrompt, 500)
    mem("prev_asst") = Util_Limit(aiResponse, 500)

    Dim newEp As String
    newEp = Mem_AppendEpisodic(mem("episodic"), userPrompt, aiResponse)
    mem("episodic") = newEp

    ' Extract any new file snapshots from agent log
    Mem_ExtractSnapshotsFromLog mem, agentLog
End Sub

' ================================================================
'  Mem_RegisterFileLoad
'  Called by MOD_FileAccess whenever a file is successfully loaded.
'  Stores: path, sheet, timestamp, and a content snapshot.
' ================================================================
Public Sub Mem_RegisterFileLoad(ByVal mem As Object, _
                                  ByVal filePath As String, _
                                  ByVal sheetName As String, _
                                  ByVal contentSnapshot As String)
    ' Update file registry
    Dim reg     As String
    Dim ts      As String
    Dim key     As String
    Dim entry   As String

    reg = mem("file_reg")
    ts  = Format(Now, "yyyy-mm-dd hh:nn")
    key = Mem_PathToKey(filePath, sheetName)

    ' Remove any existing entry for this file+sheet
    reg = Mem_RemoveRegEntry(reg, key)

    ' Add new entry
    entry = key & "|" & Mem_SafePath(filePath) & "|" & sheetName & "|" & ts
    If Len(Trim$(reg)) > 0 Then
        reg = reg & vbCrLf & entry
    Else
        reg = entry
    End If
    mem("file_reg") = reg

    ' Store content snapshot in semantic memory
    Dim snap As String
    snap = "##FILE:" & key & vbCrLf & _
           "path=" & filePath & vbCrLf & _
           "sheet=" & sheetName & vbCrLf & _
           "loaded=" & ts & vbCrLf & _
           contentSnapshot

    Mem_StoreSemanticBlock mem, key, snap

    ' Update context flags
    Mem_SetFlag mem, "last_file", filePath
    Mem_SetFlag mem, "last_sheet", sheetName
End Sub

' ================================================================
'  Mem_RecallFile
'  Retrieve a file snapshot from semantic memory.
'  Returns empty string if not found (agent should call load_file).
' ================================================================
Public Function Mem_RecallFile(ByVal mem As Object, _
                                 ByVal filePath As String, _
                                 Optional ByVal sheetName As String = "") As String
    Dim key As String
    key = Mem_PathToKey(filePath, sheetName)

    Dim block As String
    block = Mem_GetSemanticBlock(mem("semantic"), key)

    If Len(block) = 0 Then
        Mem_RecallFile = ""
    Else
        Mem_RecallFile = "[RECALLED FROM MEMORY] " & key & vbCrLf & block
    End If
End Function

' ================================================================
'  Mem_IsFileLoaded
'  Returns True if this file (+ optionally sheet) is in the registry.
' ================================================================
Public Function Mem_IsFileLoaded(ByVal mem As Object, _
                                   ByVal filePath As String, _
                                   Optional ByVal sheetName As String = "") As Boolean
    Dim key As String
    key = Mem_PathToKey(filePath, sheetName)
    Mem_IsFileLoaded = (InStr(1, mem("file_reg"), key, vbTextCompare) > 0)
End Function

' ================================================================
'  Mem_GetContextFlags
'  Read a single named flag from context_flags string.
' ================================================================
Public Function Mem_GetFlag(ByVal mem As Object, ByVal flagName As String) As String
    Dim flags  As String : flags = mem("ctx_flags")
    Dim parts() As String
    Dim i As Long

    If Len(Trim$(flags)) = 0 Then Exit Function

    parts = Split(flags, "|")
    For i = 0 To UBound(parts)
        Dim kv() As String
        kv = Split(Trim$(parts(i)), "=", 2)
        If UBound(kv) >= 1 Then
            If LCase$(Trim$(kv(0))) = LCase$(flagName) Then
                Mem_GetFlag = Trim$(kv(1))
                Exit Function
            End If
        End If
    Next i
End Function

Public Sub Mem_SetFlag(ByVal mem As Object, ByVal flagName As String, ByVal value As String)
    Dim flags  As String : flags = mem("ctx_flags")
    Dim parts() As String
    Dim i As Long
    Dim found As Boolean
    Dim out   As String

    If Len(Trim$(flags)) > 0 Then
        parts = Split(flags, "|")
        For i = 0 To UBound(parts)
            Dim kv() As String
            kv = Split(Trim$(parts(i)), "=", 2)
            If UBound(kv) >= 1 Then
                If LCase$(Trim$(kv(0))) = LCase$(flagName) Then
                    parts(i) = flagName & "=" & value
                    found = True
                End If
            End If
        Next i
        out = Join(parts, "|")
    End If

    If Not found Then
        If Len(Trim$(out)) > 0 Then out = out & "|"
        out = out & flagName & "=" & value
    End If

    mem("ctx_flags") = out
End Sub

' ================================================================
'  Mem_BuildSelfAwarenessNote
'  Returns a short text block telling AI what context it currently has.
'  Injected at top of every request so AI knows what it knows.
' ================================================================
Public Function Mem_BuildSelfAwarenessNote(ByVal mem As Object) As String
    Dim out    As String
    Dim NL     As String : NL = vbCrLf
    Dim reg    As String : reg = Trim$(mem("file_reg"))
    Dim epRows As Long   : epRows = Mem_CountEpisodicTurns(mem("episodic"))

    out = "[AGENT SELF-AWARENESS]" & NL

    If Len(reg) = 0 Then
        out = out & "  Files loaded this session: none" & NL
        out = out & "  -> If user asks about a file, call detect_path first." & NL
    Else
        out = out & "  Files loaded this session:" & NL
        Dim lines() As String
        lines = Split(reg, vbCrLf)
        Dim i As Long
        For i = 0 To UBound(lines)
            If Len(Trim$(lines(i))) > 0 Then
                Dim parts() As String
                parts = Split(lines(i), "|")
                If UBound(parts) >= 3 Then
                    out = out & "    - " & parts(1) & " [sheet: " & parts(2) & "] loaded " & parts(3) & NL
                End If
            End If
        Next i
        out = out & "  -> Use recall_file to get content without re-reading." & NL
    End If

    out = out & "  Conversation turns remembered: " & epRows & NL

    Dim lastFile As String : lastFile = Mem_GetFlag(mem, "last_file")
    If Len(lastFile) > 0 Then
        out = out & "  Last active file: " & lastFile & NL
    End If

    Mem_BuildSelfAwarenessNote = out
End Function

' ================================================================
'  EPISODIC MEMORY INTERNALS
' ================================================================

' Format: JSON-lite array stored as text
'   [T]user summary here[/T][R]assistant summary here[/R]
'   [T]...[/T][R]...[/R]
' Each turn is compact: user intent + assistant result only

Private Function Mem_AppendEpisodic(ByVal existing As String, _
                                      ByVal userText As String, _
                                      ByVal asstText As String) As String
    ' Compress to intent + result (not full text)
    Dim uSummary As String : uSummary = Mem_SummarizeText(userText, 120)
    Dim aSummary As String : aSummary = Mem_SummarizeText(asstText, 200)

    Dim newTurn As String
    newTurn = "[T]" & uSummary & "[/T][R]" & aSummary & "[/R]"

    Dim out As String
    out = Trim$(existing)
    If Len(out) > 0 Then out = out & vbCrLf
    out = out & newTurn

    ' Trim old turns if over limit
    out = Mem_TrimEpisodicToLimit(out, CFG_MEM_EPISODIC_MAX, CFG_MEM_EPISODIC_TURNS)

    Mem_AppendEpisodic = out
End Function

Private Function Mem_GetEpisodicCompact(ByVal episodic As String, _
                                          ByVal maxLen As Long) As String
    If Len(Trim$(episodic)) = 0 Then Exit Function

    ' Parse turns and format as readable exchange
    Dim lines()  As String
    Dim out      As String
    Dim i        As Long
    Dim reU      As Object
    Dim reA      As Object
    Set reU = CreateObject("VBScript.RegExp")
    Set reA = CreateObject("VBScript.RegExp")
    reU.Pattern = "\[T\](.*?)\[/T\]"
    reA.Pattern = "\[R\](.*?)\[/R\]"
    reU.Global = True : reA.Global = True

    lines = Split(episodic, vbCrLf)
    For i = 0 To UBound(lines)
        Dim ln As String : ln = Trim$(lines(i))
        If Len(ln) = 0 Then GoTo NextLine

        Dim mu As Object : Set mu = reU.Execute(ln)
        Dim ma As Object : Set ma = reA.Execute(ln)
        If mu.Count > 0 And ma.Count > 0 Then
            out = out & "U: " & mu(0).SubMatches(0) & vbCrLf
            out = out & "A: " & ma(0).SubMatches(0) & vbCrLf
        End If
NextLine:
    Next i

    Mem_GetEpisodicCompact = Util_Limit(Trim$(out), maxLen)
End Function

Private Function Mem_TrimEpisodicToLimit(ByVal ep As String, _
                                           ByVal maxChars As Long, _
                                           ByVal maxTurns As Long) As String
    ' Remove oldest turns until within limits
    Dim lines() As String
    lines = Split(ep, vbCrLf)

    ' Count turns
    Dim turnCount As Long : turnCount = 0
    Dim i As Long
    For i = 0 To UBound(lines)
        If InStr(lines(i), "[T]") > 0 Then turnCount = turnCount + 1
    Next i

    ' Drop oldest turns from front
    Dim start As Long : start = 0
    Do While (turnCount > maxTurns Or Len(ep) > maxChars) And start <= UBound(lines)
        If InStr(lines(start), "[T]") > 0 Then turnCount = turnCount - 1
        start = start + 1
        Dim remaining() As String
        ReDim remaining(0 To UBound(lines) - start)
        Dim j As Long
        For j = start To UBound(lines)
            remaining(j - start) = lines(j)
        Next j
        ep = Join(remaining, vbCrLf)
        lines = Split(ep, vbCrLf)
    Loop

    Mem_TrimEpisodicToLimit = ep
End Function

Private Function Mem_CountEpisodicTurns(ByVal ep As String) As Long
    If Len(Trim$(ep)) = 0 Then Exit Function
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "\[T\]" : re.Global = True
    Dim m As Object : Set m = re.Execute(ep)
    Mem_CountEpisodicTurns = m.Count
End Function

' ================================================================
'  SEMANTIC MEMORY INTERNALS
' ================================================================

' Semantic memory is stored as named blocks:
'   ##FILE:key_name
'   content line 1
'   content line 2
'   ##END:key_name
'
'   ##FACT:fact_key
'   distilled fact text
'   ##END:fact_key

Private Sub Mem_StoreSemanticBlock(ByVal mem As Object, _
                                     ByVal blockKey As String, _
                                     ByVal content As String)
    Dim semantic As String : semantic = mem("semantic")

    ' Remove existing block with same key
    semantic = Mem_RemoveSemanticBlock(semantic, blockKey)

    ' Limit content size
    Dim snap As String
    snap = Util_Limit(content, CFG_MEM_FILE_CONTENT_MAX)

    Dim newBlock As String
    newBlock = "##FILE:" & blockKey & vbCrLf & snap & vbCrLf & "##END:" & blockKey

    If Len(Trim$(semantic)) > 0 Then
        semantic = semantic & vbCrLf & vbCrLf & newBlock
    Else
        semantic = newBlock
    End If

    ' Trim total semantic if over max
    If Len(semantic) > CFG_MEM_SEMANTIC_MAX Then
        semantic = Mem_TrimSemanticToLimit(semantic, CFG_MEM_SEMANTIC_MAX)
    End If

    mem("semantic") = semantic
End Sub

Private Function Mem_GetSemanticBlock(ByVal semantic As String, _
                                        ByVal blockKey As String) As String
    On Error GoTo EH
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = False : re.IgnoreCase = True : re.MultiLine = True
    re.Pattern = "##FILE:" & EscapeRegex(blockKey) & "(.*?)##END:" & EscapeRegex(blockKey)
    re.Pattern = Replace(re.Pattern, ".", "[^\r\n]")   ' dot = non-newline

    ' Use a manual extraction instead (more reliable for multi-line)
    Dim startTag As String : startTag = "##FILE:" & blockKey
    Dim endTag   As String : endTag   = "##END:" & blockKey
    Dim startPos As Long   : startPos = InStr(1, semantic, startTag, vbTextCompare)
    If startPos = 0 Then Exit Function

    Dim endPos As Long : endPos = InStr(startPos, semantic, endTag, vbTextCompare)
    If endPos = 0 Then Exit Function

    Dim blockStart As Long : blockStart = startPos + Len(startTag) + 2
    Dim blockLen   As Long : blockLen   = endPos - blockStart
    If blockLen > 0 Then
        Mem_GetSemanticBlock = Mid$(semantic, blockStart, blockLen)
    End If
    Exit Function
EH:
    Mem_GetSemanticBlock = ""
End Function

Private Function Mem_RemoveSemanticBlock(ByVal semantic As String, _
                                           ByVal blockKey As String) As String
    Dim startTag As String : startTag = "##FILE:" & blockKey
    Dim endTag   As String : endTag   = "##END:" & blockKey & vbCrLf
    Dim startPos As Long   : startPos = InStr(1, semantic, startTag, vbTextCompare)
    If startPos = 0 Then Mem_RemoveSemanticBlock = semantic : Exit Function

    Dim endPos As Long : endPos = InStr(startPos, semantic, endTag, vbTextCompare)
    If endPos = 0 Then Mem_RemoveSemanticBlock = semantic : Exit Function

    Dim before As String : before = Left$(semantic, startPos - 1)
    Dim after  As String : after  = Mid$(semantic, endPos + Len(endTag))
    Mem_RemoveSemanticBlock = Trim$(before) & IIf(Len(Trim$(after)) > 0, vbCrLf & vbCrLf & Trim$(after), "")
End Function

Private Function Mem_GetRelevantSemantic(ByVal semantic As String, _
                                           ByVal fileReg As String, _
                                           ByVal userPrompt As String, _
                                           ByVal maxLen As Long) As String
    If Len(Trim$(semantic)) = 0 Then Exit Function

    Dim out      As String
    Dim promptLC As String : promptLC = LCase$(userPrompt)

    ' Extract all block keys from registry
    Dim regLines() As String
    If Len(Trim$(fileReg)) > 0 Then
        regLines = Split(fileReg, vbCrLf)
        Dim i As Long
        For i = 0 To UBound(regLines)
            If Len(Trim$(regLines(i))) = 0 Then GoTo NextReg
            Dim parts() As String
            parts = Split(regLines(i), "|")
            If UBound(parts) < 1 Then GoTo NextReg

            Dim key      As String : key  = Trim$(parts(0))
            Dim filePath As String
            If UBound(parts) >= 1 Then filePath = LCase$(Trim$(parts(1)))

            ' Check if prompt mentions this file or its name
            Dim fileName As String
            Dim lastSlash As Long : lastSlash = InStrRev(filePath, "\")
            If lastSlash > 0 Then fileName = Mid$(filePath, lastSlash + 1) Else fileName = filePath

            Dim relevant As Boolean
            relevant = False
            If InStr(promptLC, fileName) > 0 Then relevant = True
            If InStr(promptLC, "file") > 0 Then relevant = True
            If InStr(promptLC, "data") > 0 Then relevant = True
            If InStr(promptLC, "sheet") > 0 Then relevant = True
            If InStr(promptLC, "column") > 0 Then relevant = True
            If InStr(promptLC, "row") > 0 Then relevant = True
            If InStr(promptLC, "value") > 0 Then relevant = True
            If InStr(promptLC, "sum") > 0 Then relevant = True
            If InStr(promptLC, "count") > 0 Then relevant = True
            If InStr(promptLC, "average") > 0 Then relevant = True
            If InStr(promptLC, "total") > 0 Then relevant = True

            If relevant Then
                Dim block As String
                block = Mem_GetSemanticBlock(semantic, key)
                If Len(block) > 0 Then
                    If Len(out) + Len(block) < maxLen Then
                        out = out & "[" & key & "]" & vbCrLf & block & vbCrLf & vbCrLf
                    End If
                End If
            End If
NextReg:
        Next i
    End If

    Mem_GetRelevantSemantic = Trim$(out)
End Function

Private Function Mem_TrimSemanticToLimit(ByVal semantic As String, _
                                           ByVal maxLen As Long) As String
    ' Find and remove oldest ##FILE block until under limit
    Do While Len(semantic) > maxLen
        Dim firstBlock As Long : firstBlock = InStr(1, semantic, "##FILE:", vbTextCompare)
        If firstBlock = 0 Then Exit Do

        Dim nextBlock As Long : nextBlock = InStr(firstBlock + 7, semantic, "##FILE:", vbTextCompare)
        If nextBlock = 0 Then
            ' Only one block left, truncate it
            semantic = Util_Limit(semantic, maxLen)
            Exit Do
        Else
            semantic = Trim$(Mid$(semantic, nextBlock))
        End If
    Loop
    Mem_TrimSemanticToLimit = semantic
End Function

' ================================================================
'  FILE REGISTRY HELPERS
' ================================================================
Private Function Mem_FormatFileRegistry(ByVal reg As String) As String
    If Len(Trim$(reg)) = 0 Then Exit Function

    Dim out   As String
    Dim lines() As String
    lines = Split(reg, vbCrLf)
    Dim i As Long
    For i = 0 To UBound(lines)
        If Len(Trim$(lines(i))) = 0 Then GoTo NextLine2
        Dim parts() As String
        parts = Split(lines(i), "|")
        If UBound(parts) >= 3 Then
            out = out & "  " & parts(1) & _
                  IIf(Len(Trim$(parts(2))) > 0 And parts(2) <> "ALL", " [" & parts(2) & "]", "") & _
                  " (loaded " & parts(3) & ")" & vbCrLf
        End If
NextLine2:
    Next i
    Mem_FormatFileRegistry = Trim$(out)
End Function

Private Function Mem_RemoveRegEntry(ByVal reg As String, ByVal key As String) As String
    If Len(Trim$(reg)) = 0 Then Mem_RemoveRegEntry = reg : Exit Function
    Dim lines()  As String : lines = Split(reg, vbCrLf)
    Dim out      As String
    Dim i        As Long
    For i = 0 To UBound(lines)
        If Left$(Trim$(lines(i)), Len(key) + 1) <> key & "|" Then
            If Len(Trim$(lines(i))) > 0 Then
                If Len(out) > 0 Then out = out & vbCrLf
                out = out & lines(i)
            End If
        End If
    Next i
    Mem_RemoveRegEntry = out
End Function

Private Sub Mem_ExtractSnapshotsFromLog(ByVal mem As Object, ByVal agentLog As String)
    ' If a load_file or read_excel observation is in the log,
    ' we have already registered via Mem_RegisterFileLoad.
    ' This is a no-op hook for future use (e.g., extracting facts from AI responses).
End Sub

' ================================================================
'  UTILITY HELPERS
' ================================================================
Private Function Mem_PathToKey(ByVal filePath As String, _
                                 ByVal sheetName As String) As String
    Dim fName As String
    Dim lastSlash As Long : lastSlash = InStrRev(filePath, "\")
    If lastSlash > 0 Then fName = Mid$(filePath, lastSlash + 1) Else fName = filePath
    fName = LCase$(fName)
    ' Remove extension
    Dim dot As Long : dot = InStrRev(fName, ".")
    If dot > 0 Then fName = Left$(fName, dot - 1)
    ' Sanitize
    fName = Replace(Replace(Replace(fName, " ", "_"), "-", "_"), ".", "_")

    If Len(Trim$(sheetName)) > 0 And LCase$(sheetName) <> "all" Then
        Mem_PathToKey = fName & "_" & LCase$(Replace(sheetName, " ", "_"))
    Else
        Mem_PathToKey = fName
    End If
End Function

Private Function Mem_SafePath(ByVal filePath As String) As String
    ' Replace pipe chars (registry delimiter) in path
    Mem_SafePath = Replace(filePath, "|", "!")
End Function

Private Function Mem_SummarizeText(ByVal txt As String, ByVal maxLen As Long) As String
    ' Trim to first sentence or maxLen chars - for episodic compression
    txt = Trim$(Replace(Replace(txt, vbCrLf, " "), vbLf, " "))
    If Len(txt) <= maxLen Then Mem_SummarizeText = txt : Exit Function
    ' Try to cut at sentence boundary
    Dim dotPos As Long : dotPos = InStr(1, Left$(txt, maxLen), ". ")
    If dotPos > 20 Then
        Mem_SummarizeText = Left$(txt, dotPos)
    Else
        Mem_SummarizeText = Left$(txt, maxLen) & "..."
    End If
End Function

Private Function EscapeRegex(ByVal s As String) As String
    Dim specials As String
    specials = "\.^$*+?()[]{}|"
    Dim i As Long
    For i = 1 To Len(specials)
        s = Replace(s, Mid$(specials, i, 1), "\" & Mid$(specials, i, 1))
    Next i
    EscapeRegex = s
End Function

Private Function SafeRead(ByVal ws As Worksheet, ByVal addr As String) As String
    On Error Resume Next
    SafeRead = Trim$(CStr(ws.Range(addr).Value))
    On Error GoTo 0
End Function
