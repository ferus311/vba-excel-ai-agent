Option Explicit

' ==============================================================================
' MODULE: mod_AI
' PURPOSE: AI Integration using ChatGPT Add-in Function
' DESCRIPTION: Calls Application.Run("ChatGPT") with prompts from config
' ==============================================================================

' Map field name to ticket data value
Private Function GetTicketFieldValue(ticket As mod_Data.TicketData, fieldName As String) As String
    Select Case UCase(Trim(fieldName))
        Case "説明", "DESCRIPTION"
            GetTicketFieldValue = ticket.Description
        Case "障害原因（直接原因）", "DIRECT CAUSE", "DIRECT_CAUSE", "DIRECTCAUSE"
            GetTicketFieldValue = ticket.DirectCause
        Case "障害原因（真因）", "ROOT CAUSE", "ROOT_CAUSE", "ROOTCAUSE"
            GetTicketFieldValue = ticket.RootCause
        Case "影響内容", "IMPACT", "IMPACT CONTENT", "IMPACT_CONTENT"
            GetTicketFieldValue = ticket.ImpactContent
        Case "自サブシステム内の類似障害調査内容", "SIMILAR ISSUE", "SIMILAR_ISSUE", "SIMILARISSUE"
            GetTicketFieldValue = ticket.SimilarIssueInvestigation
        ' Legacy fields for backward compatibility
        Case "障害原因", "CAUSE"
            GetTicketFieldValue = ticket.Cause
        Case "障害の真因"
            GetTicketFieldValue = ticket.RootCause
        Case "サブシステム内の類似障害調査内容", "サブシステム内の類似障害調査内容／不要事由", "INVESTIGATION_CONTENT", "INVESTIGATION CONTENT"
            GetTicketFieldValue = ticket.InvestigationContent
        Case "サブシステム内の類似障害調査結果", "INVESTIGATION_RESULT", "INVESTIGATION RESULT"
            GetTicketFieldValue = ticket.InvestigationResult
        Case Else
            GetTicketFieldValue = ""
    End Select
End Function

' Get prompt template from config by field name
Private Function GetPromptByFieldName(fieldName As String) As String
    Select Case UCase(Trim(fieldName))
        Case "説明", "DESCRIPTION"
            GetPromptByFieldName = mod_Config.GetPromptDescription()
        Case "障害原因（直接原因）", "DIRECT CAUSE", "DIRECT_CAUSE", "DIRECTCAUSE"
            GetPromptByFieldName = mod_Config.GetPromptDirectCause()
        Case "障害原因（真因）", "ROOT CAUSE", "ROOT_CAUSE", "ROOTCAUSE"
            GetPromptByFieldName = mod_Config.GetPromptRootCause()
        Case "影響内容", "IMPACT", "IMPACT CONTENT", "IMPACT_CONTENT"
            GetPromptByFieldName = mod_Config.GetPromptImpact()
        Case "自サブシステム内の類似障害調査内容", "SIMILAR ISSUE", "SIMILAR_ISSUE", "SIMILARISSUE"
            GetPromptByFieldName = mod_Config.GetPromptSimilarIssue()
        ' Legacy fields for backward compatibility
        Case "障害原因", "CAUSE"
            GetPromptByFieldName = mod_Config.GetPromptCause()
        Case "障害の真因"
            GetPromptByFieldName = mod_Config.GetPromptRootCause()
        Case "サブシステム内の類似障害調査内容", "サブシステム内の類似障害調査内容／不要事由", "INVESTIGATION_CONTENT", "INVESTIGATION CONTENT"
            GetPromptByFieldName = mod_Config.GetPromptInvestigationContent()
        Case "サブシステム内の類似障害調査結果", "INVESTIGATION_RESULT", "INVESTIGATION RESULT"
            GetPromptByFieldName = mod_Config.GetPromptInvestigationResult()
        Case Else
            GetPromptByFieldName = ""
    End Select
End Function

' Process single field with ChatGPT
Private Function ProcessField(fieldValue As String, fieldName As String) As String
    On Error GoTo ErrorHandler

    ' Get config from cfg_Settings sheet
    Dim model As String
    Dim Temperature As Double
    Dim promptTemplate As String

    model = mod_Config.GetGPTModel()
    Temperature = mod_Config.GetGPTTemperature()
    promptTemplate = GetPromptByFieldName(fieldName)

    ' Validate prompt exists
    If Trim(promptTemplate) = "" Then
        ProcessField = "[エラー] プロンプトが設定されていません: " & fieldName
        Exit Function
    End If

    ' Build full prompt: [Template]\n\n対象テキスト:\n[Value]
    Dim fullPrompt As String
    fullPrompt = promptTemplate & vbCrLf & vbCrLf & "対象テキスト:" & vbCrLf & fieldValue

    ' Call ChatGPT using Application.Run
    Dim response As String
    On Error Resume Next
    response = Application.Run("ChatGPT", fullPrompt, , Temperature, 4096, 120, model)
    If Err.Number <> 0 Then
        response = "[エラー] ChatGPT呼び出し失敗: " & Err.Description
        Err.Clear
    End If
    On Error GoTo ErrorHandler

    ProcessField = response
    Exit Function

ErrorHandler:
    ProcessField = "[エラー] 処理エラー: " & Err.Description
End Function

' Main entry point: Process all AI-enabled fields for a ticket
Sub ProcessTicketWithAI(ticketID As String)
    On Error GoTo ErrorHandler

    ' Validate ChatGPT Add-in is available (quick test)
    Dim testResult As String
    On Error Resume Next
    testResult = Application.Run("ChatGPT", "test", , 0.1, 10, 5, "gpt-4o")
    Dim chatGPTAvailable As Boolean
    chatGPTAvailable = (Err.Number = 0)
    On Error GoTo ErrorHandler

    If Not chatGPTAvailable Then
        MsgBox "ChatGPT Add-inが利用できません。" & vbCrLf & vbCrLf & _
               "ChatGPT for Excel Add-inがインストールされ、有効になっているか確認してください。", _
               vbExclamation, "AI処理エラー"
        Exit Sub
    End If

    ' Get ticket data from DB2 (already populated from API)
    Dim ticket As mod_Data.TicketData
    ticket = mod_Data.GetTicketByID(ticketID)

    If ticket.ID = "" Then
        MsgBox "チケットが見つかりません！", vbExclamation
        Exit Sub
    End If

    ' Get AI-enabled fields list from config
    Dim aiFields As Variant
    aiFields = mod_Config.GetAIEnabledFields()

    If UBound(aiFields) < LBound(aiFields) Then
        MsgBox "AI有効なフィールドが設定されていません！", vbInformation
        Exit Sub
    End If

    ' Show progress
    Application.StatusBar = "AI処理中: チケット #" & ticketID & " を分析中..."
    Application.ScreenUpdating = False

    ' Process each field
    Dim i As Long
    Dim processedCount As Long
    processedCount = 0

    For i = LBound(aiFields) To UBound(aiFields)
        Dim fieldName As String
        fieldName = aiFields(i)

        ' Get field value from ticket
        Dim fieldValue As String
        fieldValue = GetTicketFieldValue(ticket, fieldName)

        processedCount = processedCount + 1
        Application.StatusBar = "AI処理中: " & fieldName & " (" & processedCount & ")"

        ' Call ChatGPT
        Dim result As String
        result = ProcessField(fieldValue, fieldName)

        ' Update UI immediately
        mod_UI_Detail.UpdateAIField fieldName, result

        ' Save to database
        mod_Data.UpdateAIResult ticketID, fieldName, result

        DoEvents
    Next i

    Application.ScreenUpdating = True
    Application.StatusBar = False

    MsgBox "AI分析が完了しました！", vbInformation
    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    MsgBox "AI処理中にエラーが発生しました: " & Err.Description, vbCritical
End Sub

' Test ChatGPT connection
Sub TestAIConnection()
    Dim model As String
    Dim Temperature As Double

    model = mod_Config.GetGPTModel()
    Temperature = mod_Config.GetGPTTemperature()

    If Trim(model) = "" Then
        MsgBox "cfg_SettingsシートでGPTモデルを設定してください。", vbExclamation
        Exit Sub
    End If

    Dim testPrompt As String
    testPrompt = "短い挨拶で返信してください。" & vbCrLf & vbCrLf & "対象テキスト:" & vbCrLf & "こんにちは、これはテストです。"

    Dim result As String
    On Error Resume Next
    result = Application.Run("ChatGPT", testPrompt, , Temperature, 4096, 120, model)
    If Err.Number <> 0 Then
        result = "[エラー] ChatGPT呼び出し失敗: " & Err.Description & vbCrLf & vbCrLf & _
                 "ChatGPT Add-inがインストールされているか確認してください。"
        Err.Clear
    End If
    On Error GoTo 0

    MsgBox "テスト結果:" & vbCrLf & vbCrLf & result, vbInformation
End Sub
