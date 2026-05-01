Attribute VB_Name = "MOD_Config"
Option Explicit

' ================================================================
'  MOD_Config  -  Central configuration for the Excel AI Agent.
'
'  NOTE: VBA Public Const cannot call Chr() at module level.
'        Multi-line strings are exposed as Functions instead.
' ================================================================

' --- Bridge sheet -------------------------------------------------
Public Const CFG_BRIDGE_SHEET      As String = "AI_BRIDGE"

' --- API backend --------------------------------------------------
' CFG_USE_ADDIN = True  -> call ChatGPT Excel Add-in
' CFG_USE_ADDIN = False -> call REST API directly (default)
Public Const CFG_USE_ADDIN         As Boolean = False

' REST endpoint:
'   Anthropic -> https://api.anthropic.com/v1/messages
'   OpenAI    -> https://api.openai.com/v1/chat/completions
Public Const CFG_ENDPOINT          As String = "https://api.openai.com/v1/chat/completions"

' Model:
'   Anthropic -> claude-sonnet-4-20250514 | claude-opus-4-20250514
'   OpenAI    -> gpt-4o | gpt-4o-mini
Public Const CFG_MODEL             As String = "gpt-4o"

' --- Inference ---------------------------------------------------
Public Const CFG_MAX_TOKENS        As Long   = 4096
Public Const CFG_TIMEOUT           As Long   = 120
Public Const CFG_TEMPERATURE       As Double = 0.2

' --- API key (first non-empty wins) ------------------------------
'   Option A: paste below (not recommended for shared files)
'   Option B: env var ANTHROPIC_API_KEY or OPENAI_API_KEY
'   Option C: type into cell B2 of AI_BRIDGE sheet at runtime
Public Const CFG_API_KEY_INLINE    As String = ""

' --- Agent loop --------------------------------------------------
Public Const CFG_MAX_STEPS         As Long = 8
Public Const CFG_AGENT_TIMEOUT_S   As Long = 300

' ================================================================
'  MEMORY SYSTEM  -  3-tier architecture
'
'  TIER 1: Working Memory (per-request scratchpad, NOT persisted)
'    -> agent loop steps, observations for current request only
'    -> flushed after every request
'    -> max chars fed into prompt: CFG_MEM_WORKING_IN_PROMPT
'
'  TIER 2: Episodic Memory (short-term, persisted in B9)
'    -> last N conversation turns (user+assistant summaries)
'    -> ALWAYS included in every prompt (compact form)
'    -> auto-compresses when exceeds CFG_MEM_EPISODIC_MAX
'
'  TIER 3: Semantic Memory (long-term, persisted in B10)
'    -> distilled facts: file contents, column schemas, key values
'    -> loaded ONLY when relevant keywords detected in prompt
'    -> split into: file_registry | facts | summaries
' ================================================================

' Tier 1 - Working (scratchpad fed into prompt)
Public Const CFG_MEM_WORKING_IN_PROMPT  As Long = 8000

' Tier 2 - Episodic (short-term conversation turns)
Public Const CFG_MEM_EPISODIC_MAX       As Long = 4000   ' max stored
Public Const CFG_MEM_EPISODIC_IN_PROMPT As Long = 2000   ' max sent per request
Public Const CFG_MEM_EPISODIC_TURNS     As Long = 6      ' max turns to keep

' Tier 3 - Semantic (long-term facts + file contents)
Public Const CFG_MEM_SEMANTIC_MAX       As Long = 20000  ' max stored total
Public Const CFG_MEM_SEMANTIC_IN_PROMPT As Long = 3000   ' max sent per request
Public Const CFG_MEM_FILE_CONTENT_MAX   As Long = 8000   ' max per file snapshot

' Prompt assembly budget (total chars sent to API per request)
' System prompt ~1500 + episodic ~2000 + semantic ~3000 + user ~2000 = ~8500
' This keeps fast/simple questions lean; complex file questions expand naturally
Public Const CFG_PROMPT_BUDGET         As Long = 20000

' Max chars of raw user prompt passed into the agent loop
Public Const CFG_MAX_PROMPT_IN         As Long = 6000

' --- File reader limits ------------------------------------------
Public Const CFG_MAX_SHEETS            As Long = 8
Public Const CFG_MAX_ROWS              As Long = 50
Public Const CFG_MAX_COLS              As Long = 15
Public Const CFG_MAX_CELL_CHARS        As Long = 200
Public Const CFG_MAX_EXT_CTX           As Long = 12000

' ================================================================
'  AI_BRIDGE sheet layout
'
'  Column A (data):
'    A1  req_id          A2  user_prompt     A3  status
'    A4  ai_response     A5  error_msg       A6  agent_log
'
'  Column B (config + memory):
'    B2  api_key         B3  model           B4  temperature
'    B6  prev_user       B7  prev_assistant  B8  signal_path
'    B9  episodic_mem    B10 semantic_mem
'    B11 file_registry   B12 context_flags
'
'  context_flags (B12) - pipe-separated key=value pairs:
'    last_file=C:\...\file.xlsx|last_sheet=Sheet1|files_loaded=file1.xlsx,file2.csv
' ================================================================
Public Const CFG_ROW_REQID         As String = "A1"
Public Const CFG_ROW_PROMPT        As String = "A2"
Public Const CFG_ROW_STATUS        As String = "A3"
Public Const CFG_ROW_RESPONSE      As String = "A4"
Public Const CFG_ROW_ERROR         As String = "A5"
Public Const CFG_ROW_LOG           As String = "A6"
Public Const CFG_ROW_APIKEY        As String = "B2"
Public Const CFG_ROW_MODEL         As String = "B3"
Public Const CFG_ROW_TEMP          As String = "B4"
Public Const CFG_ROW_PREV_USER     As String = "B6"
Public Const CFG_ROW_PREV_ASST     As String = "B7"
Public Const CFG_ROW_SIGNAL        As String = "B8"
Public Const CFG_ROW_EPISODIC      As String = "B9"
Public Const CFG_ROW_SEMANTIC      As String = "B10"
Public Const CFG_ROW_FILE_REG      As String = "B11"
Public Const CFG_ROW_CTX_FLAGS     As String = "B12"

' ================================================================
'  Config_SystemPrompt
'  Defined as Function (not Const) - VBA Const cannot use Chr().
'  Split into multiple assignments to stay under VBA's ~1024 char
'  per-statement limit for string concatenation.
' ================================================================
Public Function Config_SystemPrompt() As String
    Dim s As String
    Dim NL As String
    NL = vbCrLf

    ' --- Identity & format ---
    s = "You are an Excel AI Agent with persistent memory and file access." & NL
    s = s & NL
    s = s & "TOOL CALL FORMAT" & NL
    s = s & "Output EXACTLY one XML tag per action, on its own line:" & NL
    s = s & "  <action tool=""TOOL_NAME"" param1=""VALUE1"" ... />" & NL
    s = s & NL

    ' --- Tools block ---
    s = s & "AVAILABLE TOOLS" & NL
    s = s & "  detect_path   path=""C:\any\path""" & NL
    s = s & "    Auto-detects if path is a file or folder." & NL
    s = s & "    USE FIRST whenever user provides any path." & NL
    s = s & NL
    s = s & "  list_folder   path=""C:\folder""" & NL
    s = s & "    Lists all Excel/CSV files in folder." & NL
    s = s & NL
    s = s & "  load_file     path=""C:\file.xlsx""  sheet=""Sheet1""" & NL
    s = s & "    Loads FULL content into memory. Prefer over read_excel" & NL
    s = s & "    when answering questions about data." & NL
    s = s & NL
    s = s & "  read_excel    path=""C:\file.xlsx""  sheet=""Sheet1""  (sheet optional)" & NL
    s = s & "    Reads workbook for quick inspection." & NL
    s = s & NL
    s = s & "  read_active   sheet=""Sheet1""  (sheet optional)" & NL
    s = s & "    Reads the currently active workbook in Excel." & NL
    s = s & NL
    s = s & "  get_cell      path=""...xlsx""  sheet=""Sheet1""  cell=""A1""" & NL
    s = s & "    Returns value of one cell." & NL
    s = s & NL
    s = s & "  write_cell    path=""...xlsx""  sheet=""Sheet1""  cell=""A1""  value=""v""" & NL
    s = s & "    Writes a value into a cell." & NL
    s = s & NL
    s = s & "  run_formula   path=""...xlsx""  sheet=""Sheet1""  cell=""B2""  formula=""=SUM(...)""" & NL
    s = s & "    Writes a formula and returns the computed result." & NL
    s = s & NL
    s = s & "  recall_file   path=""C:\file.xlsx""" & NL
    s = s & "    Retrieves previously loaded file content from memory." & NL
    s = s & "    USE THIS before load_file to avoid redundant disk reads." & NL
    s = s & NL

    ' --- Self-awareness rules ---
    s = s & "SELF-AWARENESS RULES" & NL
    s = s & "  - If [FILE REGISTRY] shows a file was loaded, use recall_file first." & NL
    s = s & "  - If [LOADED FILES] is empty and user asks about a file, call detect_path." & NL
    s = s & "  - If unsure about file data, call recall_file or load_file." & NL
    s = s & "  - NEVER fabricate cell values. Always read first." & NL
    s = s & "  - After listing a folder, ASK which file to open." & NL
    s = s & "  - After inspecting a file, ASK which sheet to read in detail." & NL
    s = s & NL

    ' --- Efficiency rules ---
    s = s & "EFFICIENCY RULES" & NL
    s = s & "  - For simple questions (math, definitions), answer directly." & NL
    s = s & "  - Only call tools when actually needed." & NL
    s = s & "  - Always prefix reasoning with [Thought] before an action."

    Config_SystemPrompt = s
End Function

' ================================================================
'  Runtime accessors
' ================================================================
Public Function Config_GetApiKey() As String
    If Len(Trim$(CFG_API_KEY_INLINE)) > 0 Then
        Config_GetApiKey = Trim$(CFG_API_KEY_INLINE) : Exit Function
    End If
    Dim envKey As String
    envKey = Environ$("ANTHROPIC_API_KEY")
    If Len(Trim$(envKey)) = 0 Then envKey = Environ$("OPENAI_API_KEY")
    If Len(Trim$(envKey)) > 0 Then Config_GetApiKey = Trim$(envKey) : Exit Function

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(CFG_BRIDGE_SHEET)
    On Error GoTo 0
    If Not ws Is Nothing Then Config_GetApiKey = Trim$(CStr(ws.Range(CFG_ROW_APIKEY).Value))
End Function

Public Function Config_GetModel() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(CFG_BRIDGE_SHEET)
    On Error GoTo 0
    If Not ws Is Nothing Then
        Dim v As String : v = Trim$(CStr(ws.Range(CFG_ROW_MODEL).Value))
        If Len(v) > 0 Then Config_GetModel = v : Exit Function
    End If
    Config_GetModel = CFG_MODEL
End Function

Public Function Config_GetTemperature() As Double
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(CFG_BRIDGE_SHEET)
    On Error GoTo 0
    If Not ws Is Nothing Then
        Dim v As String : v = Trim$(CStr(ws.Range(CFG_ROW_TEMP).Value))
        If Len(v) > 0 Then Config_GetTemperature = CDbl(v) : Exit Function
    End If
    Config_GetTemperature = CFG_TEMPERATURE
End Function
