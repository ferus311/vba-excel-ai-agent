' Excel bridge helpers for HTA/IE
Function VBS_GetRunningExcel()
    On Error Resume Next
    Dim obj
    Set obj = GetObject(, "Excel.Application")
    If Err.Number <> 0 Then
        Set VBS_GetRunningExcel = Nothing
    Else
        Set VBS_GetRunningExcel = obj
    End If
    On Error GoTo 0
End Function

Function VBS_GetExcelByPath(filePath)
    On Error Resume Next
    Dim obj
    Set obj = GetObject(filePath)
    If Err.Number <> 0 Then
        Set VBS_GetExcelByPath = Nothing
    Else
        Set VBS_GetExcelByPath = obj
    End If
    On Error GoTo 0
End Function
