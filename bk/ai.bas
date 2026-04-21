Attribute VB_Name = "ai"
Option Explicit

' Bridge sheet protocol:
' A1: request id
' A2: user prompt
' A3: status (pending/done/error)
' A4: AI response
' A5: error message

Private Const BRIDGE_SHEET_NAME As String = "AI_BRIDGE"
Private Const OPENAI_ENDPOINT As String = "https://api.openai.com/v1/chat/completions"
Private Const OPENAI_API_KEY_LOCAL As String = "" ' Set your API key here if needed.
Private Const DEFAULT_SYSTEM_PROMPT As String = "You are a helpful Excel assistant. Keep answers concise and practical."

Public Sub LaunchChatMVP()
	On Error GoTo EH

	EnsureBridgeSheet True

	Dim htaPath As String
	htaPath = ThisWorkbook.Path & "\\chatbot-ui.hta"

	If Dir$(htaPath) = "" Then
		MsgBox "File not found: " & htaPath, vbExclamation
		Exit Sub
	End If

	Dim launchUrl As String
	launchUrl = htaPath & "?wb=" & UrlEncode(ThisWorkbook.FullName)

	Shell "mshta.exe """ & launchUrl & """", vbNormalFocus
	Exit Sub

EH:
	MsgBox "LaunchChatMVP error: " & Err.Description, vbCritical
End Sub

Public Sub AI_ProcessBridgeRequest()
	On Error GoTo EH

	Dim ws As Worksheet
	Set ws = EnsureBridgeSheet()

	Dim reqId As String
	Dim prompt As String
	reqId = Trim$(CStr(ws.Range("A1").Value))
	prompt = Trim$(CStr(ws.Range("A2").Value))

	If Len(prompt) = 0 Then
		ws.Range("A3").Value = "error"
		ws.Range("A5").Value = "Prompt is empty."
		Exit Sub
	End If

	ws.Range("A3").Value = "pending"
	ws.Range("A4").Value = ""
	ws.Range("A5").Value = ""

	Dim aiText As String
	aiText = CallOpenAI(prompt)

	ws.Range("A1").Value = reqId
	ws.Range("A3").Value = "done"
	ws.Range("A4").Value = aiText
	ws.Range("A5").Value = ""
	Exit Sub

EH:
	ws.Range("A3").Value = "error"
	ws.Range("A5").Value = Err.Description
End Sub

Private Function CallOpenAI(ByVal prompt As String) As String
	Dim apiKey As String
	apiKey = GetApiKey()

	If Len(apiKey) = 0 Then
		Err.Raise vbObjectError + 1000, "CallOpenAI", _
				  "Missing OPENAI_API_KEY (environment variable) or value in AI_BRIDGE!B2."
	End If

	CallOpenAI = Call_LLM_API(DEFAULT_SYSTEM_PROMPT, prompt, apiKey)

	If Len(CallOpenAI) = 0 Then
		Err.Raise vbObjectError + 1002, "CallOpenAI", _
				  "Unable to parse assistant content from API response."
	End If
End Function

Private Function UrlEncode(ByVal s As String) As String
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

	UrlEncode = outText
End Function

Function Call_LLM_API(systemPrompt As String, userText As String, apiKey As String) As String
	Dim http As Object
	Dim requestBody As String
	Dim responseText As String
	Dim modelName As String

	modelName = GetModelName()

	Set http = CreateObject("MSXML2.XMLHTTP.6.0")

	' For MVP, sanitize text before embedding into JSON.
	Dim cleanSystemPrompt As String
	Dim cleanUserText As String
	cleanSystemPrompt = Replace(Replace(Replace(systemPrompt, "\", "\\"), Chr$(34), "'"), vbCrLf, "\n")
	cleanUserText = Replace(Replace(Replace(userText, "\", "\\"), Chr$(34), "'"), vbCrLf, "\n")

	requestBody = "{""model"": """ & modelName & """, ""messages"": [" & _
				  "{""role"": ""system"", ""content"": """ & cleanSystemPrompt & """}," & _
				  "{""role"": ""user"", ""content"": """ & cleanUserText & """}" & _
				  "], ""temperature"": 0.2}"

	http.Open "POST", OPENAI_ENDPOINT, False
	http.setRequestHeader "Content-Type", "application/json"
	http.setRequestHeader "Authorization", "Bearer " & apiKey
	http.send requestBody

	If CLng(http.Status) < 200 Or CLng(http.Status) >= 300 Then
		Err.Raise vbObjectError + 1001, "Call_LLM_API", _
				  "OpenAI API HTTP error " & CStr(http.Status) & ": " & Left$(http.responseText, 500)
	End If

	responseText = CStr(http.responseText)
	Call_LLM_API = ParseAssistantMessage(responseText)
End Function

Private Function ParseAssistantMessage(ByVal jsonText As String) As String
	Dim re As Object
	Set re = CreateObject("VBScript.RegExp")

	re.Global = False
	re.IgnoreCase = True
	re.MultiLine = True
	re.Pattern = """content""\s*:\s*""((?:\\.|[^""\\])*)"""

	Dim matches As Object
	Set matches = re.Execute(jsonText)

	If matches.Count = 0 Then
		ParseAssistantMessage = ""
		Exit Function
	End If

	ParseAssistantMessage = JsonUnescape(matches(0).SubMatches(0))
End Function

Private Function JsonEscape(ByVal s As String) As String
	Dim t As String
	t = s
	t = Replace(t, "\", "\\")
	t = Replace(t, Chr$(34), Chr$(92) & Chr$(34))
	t = Replace(t, vbCrLf, "\n")
	t = Replace(t, vbCr, "\n")
	t = Replace(t, vbLf, "\n")
	JsonEscape = t
End Function

Private Function JsonUnescape(ByVal s As String) As String
	Dim t As String
	t = s
	t = Replace(t, "\n", vbCrLf)
	t = Replace(t, "\r", vbCr)
	t = Replace(t, "\t", vbTab)
	t = Replace(t, Chr$(92) & Chr$(34), Chr$(34))
	t = Replace(t, "\\", Chr$(92))
	JsonUnescape = t
End Function

Private Function GetApiKey() As String
    If Len(Trim$(OPENAI_API_KEY_LOCAL)) > 0 Then
        GetApiKey = Trim$(OPENAI_API_KEY_LOCAL)
        Exit Function
    End If

	Dim keyFromEnv As String
	keyFromEnv = Trim$(Environ$("OPENAI_API_KEY"))
	If Len(keyFromEnv) > 0 Then
		GetApiKey = keyFromEnv
		Exit Function
	End If

	Dim ws As Worksheet
	Set ws = EnsureBridgeSheet()
	GetApiKey = Trim$(CStr(ws.Range("B2").Value))
End Function

Private Function GetModelName() As String
	Dim ws As Worksheet
	Set ws = EnsureBridgeSheet()

	Dim modelValue As String
	modelValue = Trim$(CStr(ws.Range("B3").Value))
	If Len(modelValue) = 0 Then
		modelValue = "gpt-4o-mini"
		ws.Range("B3").Value = modelValue
	End If

	GetModelName = modelValue
End Function

Private Function EnsureBridgeSheet(Optional ByVal resetBridge As Boolean = False) As Worksheet
	Dim ws As Worksheet
	Dim isNewSheet As Boolean

	On Error Resume Next
	Set ws = ThisWorkbook.Worksheets(BRIDGE_SHEET_NAME)
	On Error GoTo 0

	If ws Is Nothing Then
		Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
		ws.Name = BRIDGE_SHEET_NAME
		isNewSheet = True
	End If

	ws.Range("A1").EntireColumn.ColumnWidth = 42
	If isNewSheet Or resetBridge Then
		ws.Range("A1").Value = ""
		ws.Range("A2").Value = ""
		ws.Range("A3").Value = "ready"
		ws.Range("A4").Value = ""
		ws.Range("A5").Value = ""
	End If
	ws.Range("B1").Value = "Config"
	If Len(Trim$(CStr(ws.Range("B2").Value))) = 0 Then
		ws.Range("B2").Value = ""
	End If
	If Len(Trim$(CStr(ws.Range("B3").Value))) = 0 Then
		ws.Range("B3").Value = "gpt-4o-mini"
	End If

	Set EnsureBridgeSheet = ws
End Function
