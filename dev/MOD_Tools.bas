Attribute VB_Name = "MOD_Tools"
Option Explicit

' ================================================================
'  MOD_Tools  -  Tool dispatcher for the Excel AI Agent.
'
'  Thin routing layer: parses <action /> XML and calls the right
'  implementation. Memory object (mem) is passed through so
'  FA_LoadFile and FA_RecallFile can register/read snapshots.
'
'  File/folder operations -> MOD_FileAccess (FA_*)
'  Memory operations      -> MOD_Memory (Mem_*)
' ================================================================

' ----------------------------------------------------------------
'  Tool_Dispatch
'  Parse <action tool="..." ... /> and route to implementation.
'  mem: the live memory Dictionary from MOD_Memory (can be Nothing)
' ----------------------------------------------------------------
Public Function Tool_Dispatch(ByVal actionXml As String, _
                               Optional ByVal mem As Object = Nothing) As String
    On Error GoTo EH

    Dim toolName As String
    toolName = LCase$(Trim$(XmlAttr(actionXml, "tool")))

    Select Case toolName

        ' --- Smart path detection --------------------------------
        Case "detect_path"
            Tool_Dispatch = FA_DetectPath( _
                XmlAttr(actionXml, "path"), mem)

        ' --- Folder listing --------------------------------------
        Case "list_folder"
            Tool_Dispatch = FA_ListFolder(XmlAttr(actionXml, "path"))

        ' --- Full load + memory registration ---------------------
        Case "load_file"
            Tool_Dispatch = FA_LoadFile( _
                XmlAttr(actionXml, "path"), _
                XmlAttr(actionXml, "sheet"), _
                mem)

        ' --- Memory recall (no disk read) ------------------------
        Case "recall_file"
            Tool_Dispatch = FA_RecallFile( _
                XmlAttr(actionXml, "path"), _
                XmlAttr(actionXml, "sheet"), _
                mem)

        ' --- Standard file reads ---------------------------------
        Case "read_excel"
            Tool_Dispatch = FA_ReadExcel( _
                XmlAttr(actionXml, "path"), _
                XmlAttr(actionXml, "sheet"))

        Case "read_active"
            Tool_Dispatch = FA_ReadActive(XmlAttr(actionXml, "sheet"))

        Case "get_cell"
            Tool_Dispatch = FA_GetCell( _
                XmlAttr(actionXml, "path"), _
                XmlAttr(actionXml, "sheet"), _
                XmlAttr(actionXml, "cell"))

        ' --- File writes -----------------------------------------
        Case "write_cell"
            Tool_Dispatch = FA_WriteCell( _
                XmlAttr(actionXml, "path"), _
                XmlAttr(actionXml, "sheet"), _
                XmlAttr(actionXml, "cell"), _
                XmlAttr(actionXml, "value"))

        Case "run_formula"
            Tool_Dispatch = FA_RunFormula( _
                XmlAttr(actionXml, "path"), _
                XmlAttr(actionXml, "sheet"), _
                XmlAttr(actionXml, "cell"), _
                XmlAttr(actionXml, "formula"))

        Case Else
            Tool_Dispatch = "[ERROR] Unknown tool: """ & toolName & """." & vbCrLf & _
                "Valid tools: detect_path, list_folder, load_file, recall_file, " & _
                "read_excel, read_active, get_cell, write_cell, run_formula."
    End Select

    Exit Function
EH:
    Tool_Dispatch = "[ERROR] Tool_Dispatch [" & XmlAttr(actionXml, "tool") & "]: " & Err.Description
End Function

' ================================================================
'  XmlAttr  -  Extract one attribute value from an XML tag.
'  XmlAttr("<action tool=""read_excel"" path=""C:\a.xlsx""/>", "path")
'  returns: C:\a.xlsx
' ================================================================
Public Function XmlAttr(ByVal xmlText As String, ByVal attrName As String) As String
    On Error GoTo EH
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Global     = False
    re.Pattern    = attrName & "\s*=\s*""([^""]*)""|" & attrName & "\s*=\s*'([^']*)'"
    Dim m As Object : Set m = re.Execute(xmlText)
    If m.Count > 0 Then
        XmlAttr = IIf(Len(m(0).SubMatches(0)) > 0, m(0).SubMatches(0), m(0).SubMatches(1))
    End If
    Exit Function
EH:
    XmlAttr = ""
End Function

' ================================================================
'  Shared utility functions used by all modules
' ================================================================
Public Function Util_Limit(ByVal txt As String, ByVal maxLen As Long) As String
    If Len(txt) <= maxLen Then
        Util_Limit = txt
    Else
        Util_Limit = Left$(txt, maxLen) & vbCrLf & "[...truncated at " & maxLen & " chars]"
    End If
End Function

Public Function Util_JsonEsc(ByVal s As String) As String
    Dim t As String : t = s
    t = Replace(t, "\", "\\")
    t = Replace(t, Chr$(34), "\" & Chr$(34))
    t = Replace(t, vbCrLf, "\n")
    t = Replace(t, vbCr, "\n")
    t = Replace(t, vbLf, "\n")
    t = Replace(t, vbTab, "\t")
    Util_JsonEsc = t
End Function

Public Function Util_JsonUnesc(ByVal s As String) As String
    Dim t As String : t = s
    t = Replace(t, "\n", vbCrLf)
    t = Replace(t, "\r", "")
    t = Replace(t, "\t", vbTab)
    t = Replace(t, "\" & Chr$(34), Chr$(34))
    t = Replace(t, "\\", "\")
    Util_JsonUnesc = t
End Function
