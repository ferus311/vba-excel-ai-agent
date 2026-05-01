Attribute VB_Name = "MOD_FileAccess"
Option Explicit

' ================================================================
'  MOD_FileAccess  -  Smart file and folder access.
'
'  Every successful file load is registered into MOD_Memory
'  so the AI can recall content without re-reading the disk.
'
'  Public API (called from MOD_Tools via Tool_Dispatch):
'    FA_DetectPath    - auto-detect path type and return info
'    FA_ListFolder    - list Excel/CSV files in a folder
'    FA_LoadFile      - full load + register into memory
'    FA_RecallFile    - retrieve from memory (no disk read)
'    FA_ReadExcel     - standard read (no memory registration)
'    FA_ReadActive    - read active workbook
'    FA_GetCell       - read one cell
'    FA_WriteCell     - write one cell
'    FA_RunFormula    - write formula + return result
' ================================================================

' ================================================================
'  FA_DetectPath
'  Smart entry-point: given ANY path, detect type and respond.
' ================================================================
Public Function FA_DetectPath(ByVal inputPath As String, _
                               Optional ByVal mem As Object = Nothing) As String
    On Error GoTo EH

    inputPath = NormalizePath(Trim$(inputPath))
    If Len(inputPath) = 0 Then
        FA_DetectPath = "[ERROR] detect_path: no path provided."
        Exit Function
    End If

    Dim attrVal As Long
    On Error Resume Next : attrVal = GetAttr(inputPath) : Dim attrErr As Long : attrErr = Err.Number : On Error GoTo EH

    If attrErr <> 0 Then
        FA_DetectPath = "[NOT FOUND] Path does not exist: " & inputPath & vbCrLf & _
                        "Please verify the path and try again."
        Exit Function
    End If

    If (attrVal And vbDirectory) = vbDirectory Then
        FA_DetectPath = FA_ListFolder(inputPath)
    Else
        FA_DetectPath = FA_InspectFile(inputPath)
    End If
    Exit Function
EH:
    FA_DetectPath = "[ERROR] detect_path: " & Err.Description
End Function

' ================================================================
'  FA_ListFolder
'  List all Excel + CSV files in a folder.
' ================================================================
Public Function FA_ListFolder(ByVal folderPath As String) As String
    On Error GoTo EH

    folderPath = NormalizePath(Trim$(folderPath))
    If Len(folderPath) = 0 Then FA_ListFolder = "[ERROR] list_folder: path required." : Exit Function

    Dim attrVal As Long
    On Error Resume Next : attrVal = GetAttr(folderPath) : On Error GoTo EH
    If (attrVal And vbDirectory) = 0 Then
        FA_ListFolder = "[ERROR] list_folder: not a folder: " & folderPath
        Exit Function
    End If

    Dim lines(0 To 300) As String
    Dim count   As Long : count = 0
    Dim fName   As String
    Dim ext     As Variant

    For Each ext In Array("*.xlsx", "*.xlsm", "*.xlsb", "*.xls", "*.csv")
        fName = Dir$(folderPath & "\" & CStr(ext))
        Do While Len(fName) > 0
            count = count + 1
            lines(count) = "  [" & count & "] " & fName & "  (" & CStr(ext) & ")"
            fName = Dir$()
        Loop
    Next ext

    Dim result As String
    result = "PATH TYPE: folder" & vbCrLf & _
             "FOLDER: " & folderPath & vbCrLf & vbCrLf

    If count = 0 Then
        result = result & "No Excel or CSV files found." & vbCrLf & _
                          "-> Ask user if they want to check a sub-folder."
    Else
        result = result & "Found " & count & " file(s):" & vbCrLf
        Dim i As Long
        For i = 1 To count
            result = result & lines(i) & vbCrLf
        Next i
        result = result & vbCrLf & _
                          "NEXT ACTION: Ask user which file(s) to open."
    End If

    FA_ListFolder = result
    Exit Function
EH:
    FA_ListFolder = "[ERROR] list_folder: " & Err.Description
End Function

' ================================================================
'  FA_InspectFile
'  Return file metadata (sheet names, dimensions) WITHOUT cell data.
'  AI should ask which sheet before calling FA_LoadFile.
' ================================================================
Public Function FA_InspectFile(ByVal filePath As String) As String
    On Error GoTo EH

    filePath = NormalizePath(Trim$(filePath))
    If Len(filePath) = 0 Then FA_InspectFile = "[ERROR] inspect: path required." : Exit Function
    If Len(Dir$(filePath)) = 0 Then FA_InspectFile = "[ERROR] inspect: file not found: " & filePath : Exit Function

    Dim ext As String : ext = LCase$(GetExtension(filePath))

    If ext = ".csv" Then
        FA_InspectFile = FA_ReadCsvPreview(filePath, 5)  ' just 5 lines for inspection
        Exit Function
    End If

    If ext <> ".xlsx" And ext <> ".xlsm" And ext <> ".xlsb" And ext <> ".xls" Then
        FA_InspectFile = "[ERROR] inspect: unsupported file type: " & ext
        Exit Function
    End If

    Dim wb        As Workbook
    Dim openedHere As Boolean : openedHere = False
    Set wb = FA_FindOpenWB(filePath)
    If wb Is Nothing Then
        Set wb = Application.Workbooks.Open(filePath, UpdateLinks:=0, ReadOnly:=True)
        openedHere = True
    End If

    Dim result As String
    result = "PATH TYPE: Excel file" & vbCrLf & _
             "FILE: " & wb.Name & vbCrLf & _
             "FULL PATH: " & filePath & vbCrLf & _
             "TOTAL SHEETS: " & wb.Worksheets.Count & vbCrLf & _
             "SHEETS:" & vbCrLf

    Dim ws As Worksheet
    Dim n  As Long : n = 0
    For Each ws In wb.Worksheets
        n = n + 1
        Dim lr As Long : lr = FA_GetLastRow(ws)
        Dim lc As Long : lc = FA_GetLastCol(ws)
        result = result & "  [" & n & "] " & ws.Name & _
                          "  ->  " & lr & " rows x " & lc & " cols" & vbCrLf
        If n >= CFG_MAX_SHEETS Then
            result = result & "  ... (" & (wb.Worksheets.Count - n) & " more sheets)" & vbCrLf
            Exit For
        End If
    Next ws

    result = result & vbCrLf & "NEXT ACTION: Ask user which sheet to load in detail."

CleanUp:
    On Error Resume Next
    If openedHere And Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    FA_InspectFile = result
    Exit Function
EH:
    Dim msg As String : msg = Err.Description
    Resume CleanUp
    FA_InspectFile = "[ERROR] inspect: " & msg
End Function

' ================================================================
'  FA_LoadFile
'  Load FULL content of a workbook sheet and register into memory.
'  This is the preferred way to get file data into context.
'  After calling this, the AI can use recall_file instead of re-reading.
' ================================================================
Public Function FA_LoadFile(ByVal filePath As String, _
                              Optional ByVal sheetName As String = "", _
                              Optional ByVal mem As Object = Nothing) As String
    On Error GoTo EH

    filePath = NormalizePath(Trim$(filePath))
    If Len(filePath) = 0 Then FA_LoadFile = "[ERROR] load_file: path required." : Exit Function
    If Len(Dir$(filePath)) = 0 Then FA_LoadFile = "[ERROR] load_file: file not found: " & filePath : Exit Function

    Dim ext As String : ext = LCase$(GetExtension(filePath))

    Dim result   As String
    Dim snapshot As String

    If ext = ".csv" Then
        result   = FA_ReadCsvPreview(filePath, CFG_MAX_ROWS)
        snapshot = result
    ElseIf ext = ".xlsx" Or ext = ".xlsm" Or ext = ".xlsb" Or ext = ".xls" Then
        Dim wb        As Workbook
        Dim openedHere As Boolean : openedHere = False
        Set wb = FA_FindOpenWB(filePath)
        If wb Is Nothing Then
            Set wb = Application.Workbooks.Open(filePath, UpdateLinks:=0, ReadOnly:=True)
            openedHere = True
        End If

        If Len(Trim$(sheetName)) > 0 Then
            Dim ws As Worksheet
            On Error Resume Next : Set ws = wb.Worksheets(sheetName) : On Error GoTo EH
            If ws Is Nothing Then
                result = "[ERROR] Sheet """ & sheetName & """ not found in " & wb.Name
                GoTo CleanUp
            End If
            snapshot = FA_SummarizeSheet(ws, True)  ' True = full read
            result   = "Loaded: " & wb.Name & " / " & sheetName & vbCrLf & snapshot
        Else
            snapshot = FA_SummarizeWorkbook(wb, filePath, True)
            result   = snapshot
        End If
CleanUp:
        On Error Resume Next
        If openedHere And Not wb Is Nothing Then wb.Close SaveChanges:=False
        On Error GoTo 0
    Else
        FA_LoadFile = "[ERROR] load_file: unsupported file type: " & ext
        Exit Function
    End If

    ' Register into memory so AI can recall without re-reading
    If Not mem Is Nothing And Len(Trim$(snapshot)) > 0 Then
        Mem_RegisterFileLoad mem, filePath, _
            IIf(Len(Trim$(sheetName)) > 0, sheetName, "ALL"), snapshot
        result = result & vbCrLf & "[FILE REGISTERED IN MEMORY - use recall_file for future queries]"
    End If

    FA_LoadFile = Util_Limit(result, CFG_MAX_EXT_CTX)
    Exit Function
EH:
    FA_LoadFile = "[ERROR] load_file: " & Err.Description
End Function

' ================================================================
'  FA_RecallFile
'  Retrieve file content from memory without touching disk.
' ================================================================
Public Function FA_RecallFile(ByVal filePath As String, _
                                Optional ByVal sheetName As String = "", _
                                Optional ByVal mem As Object = Nothing) As String
    If mem Is Nothing Then
        FA_RecallFile = "[ERROR] recall_file: memory not available."
        Exit Function
    End If

    filePath = NormalizePath(Trim$(filePath))
    Dim recalled As String
    recalled = Mem_RecallFile(mem, filePath, sheetName)

    If Len(Trim$(recalled)) = 0 Then
        FA_RecallFile = "[NOT IN MEMORY] File not loaded yet: " & filePath & vbCrLf & _
                        "-> Call load_file to read it from disk first."
    Else
        FA_RecallFile = recalled
    End If
End Function

' ================================================================
'  FA_ReadExcel  -  Standard read (no memory registration)
'  Use FA_LoadFile for reads that should persist in context.
' ================================================================
Public Function FA_ReadExcel(ByVal filePath As String, _
                               Optional ByVal sheetName As String = "") As String
    On Error GoTo EH

    filePath = NormalizePath(Trim$(filePath))
    If Len(filePath) = 0 Then FA_ReadExcel = "[ERROR] read_excel: path required." : Exit Function
    If Len(Dir$(filePath)) = 0 Then FA_ReadExcel = "[ERROR] read_excel: file not found: " & filePath : Exit Function

    Dim wb        As Workbook
    Dim openedHere As Boolean : openedHere = False
    Set wb = FA_FindOpenWB(filePath)
    If wb Is Nothing Then
        Set wb = Application.Workbooks.Open(filePath, UpdateLinks:=0, ReadOnly:=True)
        openedHere = True
    End If

    Dim result As String
    If Len(Trim$(sheetName)) > 0 Then
        Dim ws As Worksheet
        On Error Resume Next : Set ws = wb.Worksheets(sheetName) : On Error GoTo EH
        result = IIf(ws Is Nothing, _
            "[ERROR] Sheet """ & sheetName & """ not found.", _
            "Workbook: " & wb.Name & vbCrLf & FA_SummarizeSheet(ws, False))
    Else
        result = FA_SummarizeWorkbook(wb, filePath, False)
    End If

CleanUp2:
    On Error Resume Next
    If openedHere And Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    FA_ReadExcel = Util_Limit(result, CFG_MAX_EXT_CTX)
    Exit Function
EH:
    Dim msg2 As String : msg2 = Err.Description
    Resume CleanUp2
    FA_ReadExcel = "[ERROR] read_excel: " & msg2
End Function

' ================================================================
'  FA_ReadActive
' ================================================================
Public Function FA_ReadActive(Optional ByVal sheetName As String = "") As String
    On Error GoTo EH
    Dim wb As Workbook : Set wb = ActiveWorkbook
    If wb Is Nothing Then FA_ReadActive = "[ERROR] read_active: No active workbook." : Exit Function

    Dim result As String
    If Len(Trim$(sheetName)) > 0 Then
        Dim ws As Worksheet
        On Error Resume Next : Set ws = wb.Worksheets(sheetName) : On Error GoTo EH
        result = IIf(ws Is Nothing, _
            "[ERROR] Sheet """ & sheetName & """ not found.", _
            "ActiveWorkbook: " & wb.Name & vbCrLf & FA_SummarizeSheet(ws, False))
    Else
        result = FA_SummarizeWorkbook(wb, wb.FullName, False)
    End If

    FA_ReadActive = Util_Limit(result, CFG_MAX_EXT_CTX)
    Exit Function
EH:
    FA_ReadActive = "[ERROR] read_active: " & Err.Description
End Function

' ================================================================
'  FA_GetCell
' ================================================================
Public Function FA_GetCell(ByVal filePath As String, _
                            ByVal sheetName As String, _
                            ByVal cellAddr As String) As String
    On Error GoTo EH
    filePath = NormalizePath(Trim$(filePath))

    Dim wb        As Workbook
    Dim openedHere As Boolean : openedHere = False
    If Len(filePath) = 0 Then
        Set wb = ActiveWorkbook
    Else
        Set wb = FA_FindOpenWB(filePath)
        If wb Is Nothing Then
            Set wb = Application.Workbooks.Open(filePath, UpdateLinks:=0, ReadOnly:=True)
            openedHere = True
        End If
    End If

    Dim ws As Worksheet
    On Error Resume Next : Set ws = wb.Worksheets(sheetName) : On Error GoTo EH
    If ws Is Nothing Then
        FA_GetCell = "[ERROR] get_cell: sheet not found: " & sheetName
    Else
        FA_GetCell = "Cell " & sheetName & "!" & UCase$(cellAddr) & " = " & CStr(ws.Range(cellAddr).Value)
    End If

CleanUp3:
    On Error Resume Next
    If openedHere And Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Exit Function
EH:
    FA_GetCell = "[ERROR] get_cell: " & Err.Description
    Resume CleanUp3
End Function

' ================================================================
'  FA_WriteCell
' ================================================================
Public Function FA_WriteCell(ByVal filePath As String, _
                              ByVal sheetName As String, _
                              ByVal cellAddr As String, _
                              ByVal cellValue As String) As String
    On Error GoTo EH
    filePath = NormalizePath(Trim$(filePath))

    Dim wb        As Workbook
    Dim openedHere As Boolean : openedHere = False
    If Len(filePath) = 0 Then
        Set wb = ActiveWorkbook
    Else
        If Len(Dir$(filePath)) = 0 Then FA_WriteCell = "[ERROR] write_cell: file not found: " & filePath : Exit Function
        Set wb = FA_FindOpenWB(filePath)
        If wb Is Nothing Then
            Set wb = Application.Workbooks.Open(filePath, UpdateLinks:=0, ReadOnly:=False)
            openedHere = True
        End If
    End If

    Dim ws As Worksheet
    On Error Resume Next : Set ws = wb.Worksheets(sheetName) : On Error GoTo EH
    If ws Is Nothing Then
        FA_WriteCell = "[ERROR] write_cell: sheet not found: " & sheetName
        GoTo CleanUp4
    End If

    ws.Range(cellAddr).Value = cellValue
    If openedHere Then wb.Save
    FA_WriteCell = "OK: Wrote [" & cellValue & "] to " & sheetName & "!" & UCase$(cellAddr) & " in " & wb.Name

CleanUp4:
    On Error Resume Next
    If openedHere And Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Exit Function
EH:
    FA_WriteCell = "[ERROR] write_cell: " & Err.Description
    Resume CleanUp4
End Function

' ================================================================
'  FA_RunFormula
' ================================================================
Public Function FA_RunFormula(ByVal filePath As String, _
                               ByVal sheetName As String, _
                               ByVal cellAddr As String, _
                               ByVal formulaText As String) As String
    On Error GoTo EH
    filePath = NormalizePath(Trim$(filePath))

    Dim wb        As Workbook
    Dim openedHere As Boolean : openedHere = False
    If Len(filePath) = 0 Then
        Set wb = ActiveWorkbook
    Else
        If Len(Dir$(filePath)) = 0 Then FA_RunFormula = "[ERROR] run_formula: file not found: " & filePath : Exit Function
        Set wb = FA_FindOpenWB(filePath)
        If wb Is Nothing Then
            Set wb = Application.Workbooks.Open(filePath, UpdateLinks:=0, ReadOnly:=False)
            openedHere = True
        End If
    End If

    Dim ws As Worksheet
    On Error Resume Next : Set ws = wb.Worksheets(sheetName) : On Error GoTo EH
    If ws Is Nothing Then
        FA_RunFormula = "[ERROR] run_formula: sheet not found: " & sheetName
        GoTo CleanUp5
    End If

    ws.Range(cellAddr).Formula = formulaText
    Application.Calculate
    Dim calcResult As String : calcResult = CStr(ws.Range(cellAddr).Value)
    If openedHere Then wb.Save
    FA_RunFormula = "OK: [" & formulaText & "] -> " & sheetName & "!" & UCase$(cellAddr) & " = " & calcResult

CleanUp5:
    On Error Resume Next
    If openedHere And Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    Exit Function
EH:
    FA_RunFormula = "[ERROR] run_formula: " & Err.Description
    Resume CleanUp5
End Function

' ================================================================
'  Private: workbook summarizers
' ================================================================
Private Function FA_SummarizeWorkbook(ByVal wb As Workbook, _
                                        ByVal src As String, _
                                        ByVal fullRead As Boolean) As String
    Dim out   As String
    Dim ws    As Worksheet
    Dim n     As Long
    Dim names As String

    For Each ws In wb.Worksheets : names = names & ws.Name & ", " : Next ws
    If Len(names) > 2 Then names = Left$(names, Len(names) - 2)

    out = "Workbook: " & wb.Name & vbCrLf & _
          "Path: " & src & vbCrLf & _
          "Sheets (" & wb.Worksheets.Count & "): " & names & vbCrLf & vbCrLf

    n = 0
    For Each ws In wb.Worksheets
        n = n + 1
        If n > CFG_MAX_SHEETS Then
            out = out & "[Only first " & CFG_MAX_SHEETS & " sheets shown]" & vbCrLf
            Exit For
        End If
        out = out & FA_SummarizeSheet(ws, fullRead)
        If Len(out) > CFG_MAX_EXT_CTX Then Exit For
    Next ws

    FA_SummarizeWorkbook = out
End Function

Private Function FA_SummarizeSheet(ByVal ws As Worksheet, _
                                     ByVal fullRead As Boolean) As String
    Dim lastRow As Long : lastRow = FA_GetLastRow(ws)
    Dim lastCol As Long : lastCol = FA_GetLastCol(ws)
    Dim out     As String : out = "--- Sheet: " & ws.Name & " ---" & vbCrLf

    If lastRow = 0 Or lastCol = 0 Then
        FA_SummarizeSheet = out & "(empty)" & vbCrLf
        Exit Function
    End If

    out = out & "Size: " & lastRow & " rows x " & lastCol & " cols" & vbCrLf
    out = out & "Header: " & FA_BuildRowText(ws, 1, lastCol) & vbCrLf

    Dim maxRows As Long
    If fullRead Then
        maxRows = CFG_MAX_ROWS  ' full load: more rows
    Else
        maxRows = 10            ' quick inspect: just 10 rows
    End If

    out = out & "Data rows:" & vbCrLf
    Dim limit As Long : limit = WorksheetFunction.Min(lastRow, maxRows + 1)
    Dim r     As Long
    For r = 2 To limit
        out = out & "  R" & r & ": " & FA_BuildRowText(ws, r, lastCol) & vbCrLf
    Next r
    If lastRow > limit Then
        out = out & "  ... (" & (lastRow - limit) & " more rows)" & vbCrLf
    End If

    FA_SummarizeSheet = out
End Function

Private Function FA_BuildRowText(ByVal ws As Worksheet, _
                                   ByVal r As Long, _
                                   ByVal lastCol As Long) As String
    Dim c        As Long
    Dim colLimit As Long : colLimit = WorksheetFunction.Min(lastCol, CFG_MAX_COLS)
    Dim out      As String
    Dim cellTxt  As String

    For c = 1 To colLimit
        cellTxt = Trim$(CStr(ws.Cells(r, c).Text))
        cellTxt = Replace(Replace(cellTxt, vbCrLf, " "), vbLf, " ")
        If Len(cellTxt) = 0 Then cellTxt = "-"
        If Len(cellTxt) > CFG_MAX_CELL_CHARS Then cellTxt = Left$(cellTxt, CFG_MAX_CELL_CHARS) & "~"
        If Len(out) > 0 Then out = out & " | "
        out = out & cellTxt
    Next c
    If lastCol > colLimit Then out = out & " | ..."
    FA_BuildRowText = out
End Function

Private Function FA_ReadCsvPreview(ByVal filePath As String, _
                                     ByVal maxLines As Long) As String
    On Error GoTo EH
    Dim fso  As Object : Set fso = CreateObject("Scripting.FileSystemObject")
    Dim file As Object : Set file = fso.OpenTextFile(filePath, 1, False)
    Dim out  As String
    Dim n    As Long : n = 0

    out = "PATH TYPE: CSV file" & vbCrLf & _
          "FILE: " & fso.GetFileName(filePath) & vbCrLf & vbCrLf & _
          "PREVIEW (first " & maxLines & " lines):" & vbCrLf

    Do While Not file.AtEndOfStream And n < maxLines
        n = n + 1
        out = out & "  " & n & ": " & Left$(file.ReadLine, CFG_MAX_CELL_CHARS) & vbCrLf
    Loop
    file.Close

    If Not file.AtEndOfStream Then out = out & "  ..." & vbCrLf
    FA_ReadCsvPreview = out
    Exit Function
EH:
    FA_ReadCsvPreview = "[ERROR] csv_read: " & Err.Description
End Function

' ================================================================
'  Private: low-level helpers
' ================================================================
Private Function FA_GetLastRow(ByVal ws As Worksheet) As Long
    Dim fc As Range
    On Error Resume Next
    Set fc = ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If fc Is Nothing Then FA_GetLastRow = 0 Else FA_GetLastRow = fc.Row
End Function

Private Function FA_GetLastCol(ByVal ws As Worksheet) As Long
    Dim fc As Range
    On Error Resume Next
    Set fc = ws.Cells.Find("*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If fc Is Nothing Then FA_GetLastCol = 0 Else FA_GetLastCol = fc.Column
End Function

Public Function FA_FindOpenWB(ByVal filePath As String) As Workbook
    Dim wb   As Workbook
    Dim norm As String : norm = LCase$(NormalizePath(Trim$(filePath)))
    For Each wb In Application.Workbooks
        If LCase$(NormalizePath(wb.FullName)) = norm Then
            Set FA_FindOpenWB = wb : Exit Function
        End If
    Next wb
End Function

Private Function NormalizePath(ByVal v As String) As String
    v = Trim$(v)
    If v Like "file:////*" Then v = Mid$(v, 9)
    If v Like "file:///*" Then v = Mid$(v, 8)
    v = Replace(v, "/", "\")
    Do While Len(v) > 3 And Right$(v, 1) = "\"
        v = Left$(v, Len(v) - 1)
    Loop
    NormalizePath = v
End Function

Private Function GetExtension(ByVal filePath As String) As String
    Dim dot As Long : dot = InStrRev(filePath, ".")
    If dot > 0 Then GetExtension = LCase$(Mid$(filePath, dot)) Else GetExtension = ""
End Function
